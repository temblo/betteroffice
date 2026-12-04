import { useLayoutEffect, useMemo, useRef, type Dispatch, type SetStateAction } from 'react';
import { flushSync } from 'react-dom';
import type { Translations } from '@betteroffice/pptx-i18n';
import type { ParagraphPropertiesPatch, Proposal, TextStylePatch, ThemeDefinition } from '@betteroffice/pptx';
import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { PeerlessReviewState } from '../worker/PeerlessReview';
import { invokePeerless } from '../worker/peerlessObjectCommands';
import { useMenuTranslation } from '../i18n/useMenuTranslation';
import type { PptxEditorTool } from '../components/toolbarTypes';
import type { PeerlessPresentation } from '../worker/usePeerlessPresentation';
import {
  formatPeerlessText, formattingPatch, peerlessHighlightCommand, peerlessLinkCommand, peerlessParagraphCommand,
  peerlessTextContext,
} from '../worker/peerlessTextCommands';
import { commitComposition, hitConfirmedGeometry } from '../worker/peerlessViewStore';
import { peerlessHistory } from '../worker/peerlessHistory';
import { peerlessClipboard, peerlessPaste } from '../worker/peerlessClipboard';
import { PeerlessPasteError, pastePeerlessClipboard, readClipboard, readPlainClipboard } from '../worker/peerlessPaste';
import { peerlessObjectCommand } from '../worker/peerlessObjectCommands';
import { peerlessArrangeCommand } from '../worker/peerlessArrangeCommands';
import { peerlessDeleteSlide, peerlessInsertSlide } from '../worker/peerlessSlideCommands';
import { slideLayoutChoices } from '../slideLayouts';
import { createPptxCommandController, PptxCommandAdmissionError, type PptxCommandBinding, type PptxCommandOrigin } from './createPptxCommandStore';
import {
  commandReason, DEFAULT_BULLET, DEFAULT_FONT_FAMILIES, DEFAULT_FONT_SIZES, DEFAULT_NUMBER_SCHEME, type PptxCommandEnvironment,
} from './evaluate';
import { clipboardRefusal, pptxMenuGates } from './menuGates';
import { pptxCellGates } from './cellGates';
import { pptxDesignGates } from './designGates';
import { pptxThemeGates } from './themeGates';
import { pptxMediaGates } from './mediaGates';
import { pptxMotionGates } from './motionGates';
import { pptxReviewGates, type PptxCommentAuthor } from './reviewGates';
import { peerlessCommentCommand, peerlessReviewEnvironment, subscribePeerlessComments } from '../worker/peerlessComments';
import { peerlessFindCommand } from '../worker/peerlessFind';
import { peerlessSelectedShapes } from '../worker/peerlessMotion';
import { peerlessMotionCommand, peerlessMotionEnvironment, subscribePeerlessMotion } from '../worker/peerlessMotion';
import { peerlessDesignCommand, peerlessDesignEnvironment } from '../worker/peerlessDesignCommands';
import { subscribePeerlessSlideSelection } from '../worker/peerlessSlideSelection';
import { bytesToBase64, peerlessCellFormat, peerlessPictureCommand, peerlessTableCommand } from '../worker/peerlessCellCommands';
import type { PptxCommandArgs, PptxCommandFailureCode, PptxCommandId, PptxCommandResult } from './types';

interface Origin extends PptxCommandOrigin { run: PeerlessPresentation; slideId: string | null; target: string | null; id: PptxCommandId }

const supported = new Set<PptxCommandId>(['bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'fontSizeStep',
  'cut', 'copy', 'paste', 'pasteAsPlainText', 'deleteObject', 'deleteSlide', 'duplicateSlide', 'tableInsert', 'tableDelete',
  'textColor', 'alignment', 'bulletList', 'numberedList', 'listLevel', 'lineSpacing', 'spaceBefore', 'spaceAfter',
  'highlight', 'link', 'tool', 'insertImage', 'save', 'undo', 'redo', 'shapeFill', 'shapeStrokeColor', 'shapeStrokeWidth', 'shapeAdjustment', 'zOrder', 'insertSlide',
  'rotate', 'flip', 'align', 'group', 'ungroup', 'shapeGeometry', 'duplicate', 'shapeStrokeDash', 'shapeArrows', 'zoom', 'proposalsPanel', 'proposalSelect', 'proposalDiff', 'proposalAccept', 'proposalReject', 'slideshow', 'exportPng',
  'insertTable', 'tableCellFill', 'tableBorders', 'mergeCells', 'splitCell', 'tableDistribute', 'tableStyleOptions',
  'cropPicture', 'replaceImage', 'resetPicture', 'altText', 'chartData', 'theme', 'themeColor', 'themeFont', 'insertMedia', 'mediaOptions', 'slideLayout', 'slideBackground', 'hideSlide', 'addSection',
  'renameSection', 'removeSection', 'moveSection', 'slideSize', 'editMaster', 'slideTransition', 'addAnimation', 'animation',
  'removeAnimation', 'moveAnimation', 'addComment', 'replyComment', 'editComment', 'resolveComment', 'deleteComment',
  'replaceText', 'replaceAll']);
const UNTARGETED = new Set<PptxCommandId>(['undo', 'redo', 'save', 'tool', 'insertImage', 'insertTable', 'replyComment',
  'editComment', 'resolveComment', 'deleteComment', 'replaceText', 'replaceAll']);

const IMMEDIATE = new Set<PptxCommandId>(['tool', 'insertImage', 'replaceImage', 'cropPicture', 'cut', 'copy', 'paste', 'pasteAsPlainText']);

function target(run: PeerlessPresentation): string | null {
  const selected = run.store.getSnapshot().selection;
  return selected ? JSON.stringify([selected.slideId, selected.shapeId, selected.storyId, selected.kind, selected.anchor, selected.focus]) : null;
}

function receipt(ack: PresentationCommandAck | null, env: PptxCommandEnvironment): PptxCommandResult {
  if (!ack) return { ok: false, failure: commandReason('unsupported-selection', env) };
  const refused = ack.outcomes.find((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled');
  if (refused) {
    const code: PptxCommandFailureCode = refused.reason === 'read-only' ? 'read-only'
      : refused.reason === 'bad-target' || refused.reason === 'stale-basis' ? 'target-changed'
      : refused.reason === 'invalid-payload' || refused.reason === 'invalid-offset' ? 'invalid-arguments' : 'input-failed';
    return { ok: false, failure: commandReason(code, env) };
  }
  return { ok: true, status: ack.outcomes.some((outcome) => outcome.status === 'applied') ? 'executed' : 'noop' };
}

export function usePeerlessCommandBinding(run: PeerlessPresentation | null, {
  tool, setTool, openPicture, openReplacement, startCrop, save, focus, i18n, zoom, setZoom, review, proposals, setReview, exportPng, fontFamilies,
  commentAuthor,
}: { tool: PptxEditorTool; setTool(tool: PptxEditorTool): void; openPicture(): void;
  /** Picks a file whose image replaces the selected picture's. */
  openReplacement?(): void;
  /** Shows crop handles on the selected picture; false when no picture is selected. */
  startCrop?(): boolean;
  save(): Promise<void>;
  focus(): void; i18n?: Translations; zoom: number | 'fit'; setZoom(value: number | 'fit'): void; review: PeerlessReviewState; proposals: Proposal[]; setReview: Dispatch<SetStateAction<PeerlessReviewState>>; exportPng(): Promise<void>;
  fontFamilies?: readonly string[]; commentAuthor?: PptxCommentAuthor },
  hiddenCommands?: ReadonlySet<PptxCommandId>) {
  const { t } = useMenuTranslation();
  const controller = useMemo(() => createPptxCommandController(), [run]);
  const latestHiddenCommands = useRef(hiddenCommands);
  latestHiddenCommands.current = hiddenCommands;
  const latestFontFamilies = useRef(fontFamilies);
  latestFontFamilies.current = fontFamilies;
  const latestAuthor = useRef(commentAuthor);
  latestAuthor.current = commentAuthor;
  const binding = useMemo(() => {
    const environment = (executing: boolean): PptxCommandEnvironment => {
      const view = run?.store.getSnapshot();
      let text = view ? peerlessTextContext(view) : null;
      const pending = view?.pending[view.pending.length - 1]?.intent;
      if (!text && executing && run && pending?.kind === 'selectAtPoint' &&
        hitConfirmedGeometry(run.store, pending.payload)?.kind === 'text') {
        text = { kind: 'caret', bold: 'mixed', italic: 'mixed', underline: 'mixed', strikethrough: 'mixed',
          fontFamily: null, fontSize: null, color: null, alignment: null };
      }
      const slideId = view?.confirmed?.frame.slideId;
      const slide = run?.client.state.slides.find((slide) => slide.id === slideId);
      return { status: !run?.current ? 'unavailable' : 'ready',
        readOnly: view?.editState.readOnly ?? true, reviewing: review.diff,
        pendingInput: Boolean((view?.pending.length || view?.waitingInputCount) && (!view?.editState.canUndo ||
          view?.pending.some((record) => record.intent.kind === 'undo' || record.intent.kind === 'redo'))),
        canUndo: view?.editState.canUndo ?? false, canRedo: view?.editState.canRedo ?? false,
        slide: slide ? { id: slide.id, layoutPartPath: slide.layoutPartPath } : null,
        layouts: slideLayoutChoices(
          run?.client.state.layouts,
          run?.client.state.slides.map((entry) => entry.layoutPartPath),
          t
        ),
        text, shape: view?.editState.object ?? null, theme: view?.editState.theme ?? null, tool, zoom,
        slideCount: run?.client.state.slides.length ?? 0, table: view?.editState.toolbar.table ?? null,
        clipboardRead: typeof navigator !== 'undefined' && typeof navigator.clipboard?.readText === 'function',
        clipboardWrite: typeof navigator !== 'undefined' && typeof navigator.clipboard?.writeText === 'function',
        fontFamilies: latestFontFamilies.current ?? DEFAULT_FONT_FAMILIES, fontSizes: DEFAULT_FONT_SIZES, proposals: { open: review.open, pending: proposals.map((proposal) => ({ id: proposal.id, label: proposal.note ?? proposal.agentId, stale: proposal.staleTargets.length > 0 })), canvas: { available: proposals.filter((proposal) => proposal.changes.some((change) => change.slideId === slideId || change.kind && change.kind !== 'content' || change.oldText !== change.newText || JSON.stringify(change.before) !== JSON.stringify(change.after))).map((proposal) => ({ id: proposal.id, label: proposal.note ?? proposal.agentId, stale: proposal.staleTargets.length > 0 })), selectedId: review.selectedId, diff: review.diff } },
        design: run ? peerlessDesignEnvironment(run) : undefined,
        motion: run ? peerlessMotionEnvironment(run) : undefined,
        review: run ? peerlessReviewEnvironment(run, latestAuthor.current?.name.trim() ? latestAuthor.current : null,
          peerlessSelectedShapes(run)) : undefined,
        hostDisabled: (id) => !supported.has(id),
        gates: (id, args, current) => pptxDesignGates(id, args, current) ?? pptxMotionGates(id, args, current) ??
          pptxReviewGates(id, args, current) ?? pptxMenuGates(id, args, current) ?? pptxCellGates(id, args, current) ??
          pptxThemeGates(id, args, current) ?? pptxMediaGates(id, args, current),
        translate: t };
    };
    const value: PptxCommandBinding = {
      environment,
      ordered: (id) => !IMMEDIATE.has(id),
      admit(operation) {
        try { run?.require(); return Promise.resolve(operation()); }
        catch { return Promise.reject(new PptxCommandAdmissionError('input-failed')); }
      },
      capture(id) {
        return run?.current ? { generation: 0, run, id, slideId: run.store.getSnapshot().confirmed?.frame.slideId ?? null,
          target: target(run) } as Origin : null;
      },
      resume(captured) {
        const origin = captured as Origin;
        if (!run?.current || origin.run !== run) return 'document-replaced';
        if (origin.slideId !== (run.store.getSnapshot().confirmed?.frame.slideId ?? null)) return 'target-changed';
        if (!UNTARGETED.has(origin.id) && origin.target !== target(run)) return 'target-changed';
        return null;
      },
      async perform<K extends PptxCommandId>(id: K, args: PptxCommandArgs[K], env: PptxCommandEnvironment) {
        if (!run?.current) return { ok: false, failure: commandReason('editor-unavailable', env) };
        const text = (action: Parameters<typeof formatPeerlessText>[1]) => formatPeerlessText(run.store, action);
        const cells = (patch: TextStylePatch) => peerlessCellFormat(run, env, patch);
        const format = (action: Parameters<typeof formatPeerlessText>[1]) => {
          const patch = env.table?.cells ? formattingPatch(run.store.getSnapshot().editState.toolbar.formatting, action, 18) : null;
          return patch ? cells(patch) : text(action);
        };
        let operation: Promise<PresentationCommandAck | null> | null = null;
        switch (id) {
          case 'cut': case 'copy': case 'paste': case 'pasteAsPlainText': {
            try {
              if (id === 'paste' || id === 'pasteAsPlainText') {
                const selection = run.store.getSnapshot().selection;
                const caret = selection && selection.kind !== 'object' && selection.kind !== 'shape';
                const ack = id === 'pasteAsPlainText' && caret ? await peerlessPaste(run)
                  : await (async () => {
                    const data = id === 'paste' ? await readClipboard()
                      : { files: [], html: '', text: await readPlainClipboard() };
                    await run.store.fence();
                    run.require();
                    return pastePeerlessClipboard(run, data, (key) => env.translate(key), id === 'pasteAsPlainText');
                  })().catch((error: unknown) => {
                    if (error instanceof PeerlessPasteError) return error;
                    throw error;
                  });
                run.require();
                if (ack instanceof PeerlessPasteError) {
                  return { ok: false, failure: commandReason(ack.key === 'paste.imageTooLarge' ? 'image-too-large'
                    : ack.key === 'paste.textTooLong' ? 'paste-too-long' : 'image-unsupported', env) };
                }
                const result: PptxCommandResult = ack ? receipt(ack, env) : { ok: true, status: 'noop' };
                if (result.ok) focus();
                return result;
              }
              const ack = await peerlessClipboard(run, id === 'cut', true);
              run.require();
              const result: PptxCommandResult = id === 'cut' ? receipt(ack, env) : { ok: true, status: 'executed' };
              if (result.ok) focus();
              return result;
            } catch (error) {
              const refused = clipboardRefusal(error, env);
              if (refused) return refused;
              throw error;
            }
          }
          case 'deleteObject': operation = peerlessArrangeCommand(run, { kind: 'remove' }); break;
          case 'rotate': operation = peerlessArrangeCommand(run, { kind: 'rotate', args: args as PptxCommandArgs['rotate'] }); break;
          case 'flip': operation = peerlessArrangeCommand(run, { kind: 'flip', axis: (args as PptxCommandArgs['flip']).axis }); break;
          case 'align': operation = peerlessArrangeCommand(run, { kind: 'align', ...(args as PptxCommandArgs['align']) }); break;
          case 'group': case 'ungroup': case 'duplicate': operation = peerlessArrangeCommand(run, { kind: id }); break;
          case 'shapeGeometry': operation = peerlessArrangeCommand(run, { kind: 'geometry', args: args as PptxCommandArgs['shapeGeometry'] }); break;
          case 'shapeStrokeDash': operation = peerlessArrangeCommand(run, { kind: 'stroke', stroke: { dash: (args as PptxCommandArgs['shapeStrokeDash']).dash } }); break;
          case 'shapeArrows': {
            const { start, end } = (args as PptxCommandArgs['shapeArrows']).value;
            operation = peerlessArrangeCommand(run, { kind: 'stroke', stroke: { headEnd: start, tailEnd: end } });
            break;
          }
          case 'deleteSlide': operation = peerlessDeleteSlide(run, env.slide!.id); break;
          case 'duplicateSlide': {
            const slide = run.client.state.slides.find((slide) => slide.id === env.slide!.id)!;
            operation = invokePeerless(run, { method: 'duplicateSlide', args: [slide.id, slide.index + 1] });
            break;
          }
          case 'tableInsert': case 'tableDelete': {
            const table = env.table!;
            const slideId = env.slide!.id;
            if (id === 'tableInsert') {
              const { kind, position } = args as PptxCommandArgs['tableInsert'];
              operation = kind === 'row'
                ? invokePeerless(run, { method: 'insertTableRow', args: [slideId, table.shapeId, table.row, position] })
                : invokePeerless(run, { method: 'insertTableColumn', args: [slideId, table.shapeId, table.column, position] });
            } else {
              const { kind } = args as PptxCommandArgs['tableDelete'];
              operation = kind === 'table'
                ? invokePeerless(run, { method: 'removeShape', args: [slideId, table.shapeId] })
                : kind === 'row'
                  ? invokePeerless(run, { method: 'deleteTableRow', args: [slideId, table.shapeId, table.row] })
                  : invokePeerless(run, { method: 'deleteTableColumn', args: [slideId, table.shapeId, table.column] });
            }
            break;
          }
          case 'zoom': setZoom((args as PptxCommandArgs['zoom']).scale); return { ok: true, status: 'executed' };
          case 'proposalsPanel': setReview((state) => ({ ...state, open: args === null ? !state.open : (args as PptxCommandArgs['proposalsPanel'])!.open })); return { ok: true, status: 'opened' };
          case 'proposalSelect': flushSync(() => setReview((state) => ({ ...state, slideId: null, selectedId: (args as PptxCommandArgs['proposalSelect']).proposalId }))); return { ok: true, status: 'executed' };
          case 'proposalDiff': {
            const enabled = (args as PptxCommandArgs['proposalDiff']).enabled;
            const composition = run.store.getSnapshot().composition;
            if (enabled && composition) {
              const ack = await commitComposition(run.store, composition.text, performance.now());
              const result = receipt(ack, env);
              if (!result.ok) return result;
              await run.store.fence();
              run.require();
            }
            flushSync(() => setReview((state) => ({ ...state, diff: enabled })));
            return { ok: true, status: 'executed' };
          }
          case 'slideshow': await run.store.fence(); setReview((state) => ({ ...state, presenting: true })); return { ok: true, status: 'opened' };
          case 'exportPng': await exportPng(); return { ok: true, status: 'executed' };
          case 'proposalAccept': operation = invokePeerless(run, { method: 'acceptProposal', args: [(args as PptxCommandArgs['proposalAccept']).proposalId, { force: (args as PptxCommandArgs['proposalAccept']).force }] }); setReview((state) => ({ ...state, diff: false })); break;
          case 'proposalReject': operation = invokePeerless(run, { method: 'rejectProposal', args: [(args as PptxCommandArgs['proposalReject']).proposalId] }); setReview((state) => ({ ...state, diff: false })); break;
          case 'insertSlide': operation = peerlessInsertSlide(run, (args as PptxCommandArgs['insertSlide']).layoutPartPath); break;
          case 'shapeFill': operation = peerlessObjectCommand(run, { kind: 'fill', color: (args as PptxCommandArgs['shapeFill']).color }); break;
          case 'shapeStrokeColor': operation = peerlessObjectCommand(run, { kind: 'strokeColor', color: (args as PptxCommandArgs['shapeStrokeColor']).color }); break;
          case 'shapeStrokeWidth': operation = peerlessObjectCommand(run, { kind: 'strokeWidth', points: (args as PptxCommandArgs['shapeStrokeWidth']).points }); break;
          case 'shapeAdjustment': operation = peerlessObjectCommand(run, { kind: 'adjust', ...(args as PptxCommandArgs['shapeAdjustment']) }); break;
          case 'zOrder': operation = peerlessObjectCommand(run, { kind: 'zOrder', value: (args as PptxCommandArgs['zOrder']).value }); break;
          case 'tool': setTool((args as PptxCommandArgs['tool']).value); return { ok: true, status: 'executed' };
          case 'insertImage': openPicture(); return { ok: true, status: 'opened' };
          case 'insertTable': {
            const { rows, columns } = args as PptxCommandArgs['insertTable'];
            operation = invokePeerless(run, { method: 'addTable', args: [env.slide!.id, { rows, columns }] });
            break;
          }
          case 'tableCellFill': case 'tableBorders': case 'mergeCells': case 'splitCell': case 'tableDistribute': case 'tableStyleOptions':
            operation = peerlessTableCommand(run, env, id, args as never);
            break;
          case 'theme': {
            const themeArgs = args as PptxCommandArgs['theme'];
            operation = 'builtin' in themeArgs && themeArgs.builtin !== undefined
              ? invokePeerless(run, { method: 'applyBuiltinTheme', args: [themeArgs.builtin] })
              : invokePeerless(run, { method: 'applyTheme', args: [(themeArgs as { theme: ThemeDefinition }).theme] });
            break;
          }
          case 'insertMedia': {
            const media = args as PptxCommandArgs['insertMedia'];
            operation = invokePeerless(run, { method: 'addMedia', args: [env.slide!.id, {
              contentType: media.contentType.toLowerCase(), mediaBase64: bytesToBase64(media.bytes),
              ...(media.poster ? { poster: { contentType: media.poster.contentType === 'image/jpg' ? 'image/jpeg'
                : media.poster.contentType, mediaBase64: bytesToBase64(media.poster.bytes) } } : {}),
              ...(media.options ? { options: media.options } : {}),
              ...(media.durationMs !== undefined ? { durationMs: media.durationMs } : {}),
              ...(media.name !== undefined ? { name: media.name } : {}),
            }] });
            break;
          }
          case 'mediaOptions': {
            const selected = run.store.getSnapshot().selection;
            if (selected?.kind !== 'object') return { ok: false, failure: commandReason('media-required', env) };
            operation = invokePeerless(run, { method: 'setMediaOptions',
              args: [selected.slideId, selected.shapeId, args as PptxCommandArgs['mediaOptions']] });
            break;
          }
          case 'themeColor': {
            const { slot, color } = args as PptxCommandArgs['themeColor'];
            operation = invokePeerless(run, { method: 'setThemeColor', args: [slot, color] });
            break;
          }
          case 'themeFont': {
            const { slot, typeface } = args as PptxCommandArgs['themeFont'];
            operation = invokePeerless(run, { method: 'setThemeFont', args: [slot, typeface] });
            break;
          }
          case 'cropPicture': case 'replaceImage': case 'resetPicture': case 'altText': case 'chartData': {
            if (id === 'cropPicture' && args === null) {
              return startCrop?.() ? { ok: true, status: 'opened' } : { ok: false, failure: commandReason('picture-required', env) };
            }
            if (id === 'replaceImage' && args === null) {
              if (!openReplacement) return { ok: false, failure: commandReason('unsupported-command', env) };
              openReplacement();
              return { ok: true, status: 'opened' };
            }
            operation = peerlessPictureCommand(run, id, args as never);
            break;
          }
          case 'slideLayout': case 'slideBackground': case 'hideSlide': case 'addSection': case 'renameSection':
          case 'removeSection': case 'moveSection': case 'slideSize': case 'editMaster': {
            operation = peerlessDesignCommand(run, env.design!, id, args as never, t);
            if (!operation) return { ok: false, failure: commandReason('slide-required', env) };
            break;
          }
          case 'slideTransition': case 'addAnimation': case 'animation': case 'removeAnimation': case 'moveAnimation': {
            operation = peerlessMotionCommand(run, env.motion!, id, args as never);
            if (!operation) {
              return { ok: false, failure: commandReason(id === 'slideTransition' ? 'slide-required'
                : id === 'addAnimation' ? 'shape-required' : 'animation-required', env) };
            }
            break;
          }
          case 'addComment': case 'replyComment': case 'editComment': case 'resolveComment': case 'deleteComment': {
            operation = peerlessCommentCommand(run, env.review!, id, args as never);
            if (!operation) return { ok: false, failure: commandReason(id === 'addComment' ? 'shape-required' : 'comment-required', env) };
            if (id !== 'addComment') break;
            const ack = await operation;
            run.require();
            const result = receipt(ack, env);
            if (!result.ok) return result;
            focus();
            const commentId = (ack as PresentationCommandAck & { mutationResult?: { commentId?: unknown } }).mutationResult?.commentId;
            return typeof commentId === 'string' ? { ...result, output: { commentId } } : result;
          }
          case 'replaceText': case 'replaceAll': {
            const ack = await peerlessFindCommand(run, id, args as never);
            run.require();
            const result = (ack as (PresentationCommandAck & { mutationResult?: { ok?: boolean; replaced?: unknown;
              skipped?: unknown } }) | null);
            if (!ack || ack.editResult?.ok === false || result?.mutationResult?.ok === false) {
              return { ok: false, failure: commandReason('target-changed', env) };
            }
            const done = receipt(ack, env);
            const counts = result?.mutationResult;
            return done.ok && id === 'replaceAll' && typeof counts?.replaced === 'number' && typeof counts.skipped === 'number'
              ? { ...done, output: { replaced: counts.replaced, skipped: counts.skipped } } : done;
          }
          case 'save': await save(); return { ok: true, status: 'executed' };
          case 'undo': case 'redo': operation = peerlessHistory(run.store, id); break;
          case 'bold': case 'italic': case 'underline': case 'strikethrough': operation = format(id); break;
          case 'fontFamily': operation = format({ type: 'fontFamily', value: (args as PptxCommandArgs['fontFamily']).family }); break;
          case 'fontSize': operation = format({ type: 'fontSize', value: (args as PptxCommandArgs['fontSize']).points }); break;
          case 'fontSizeStep': operation = format({ type: 'fontSizeStep', direction: (args as PptxCommandArgs['fontSizeStep']).direction, sizes: env.fontSizes }); break;
          case 'textColor': operation = format({ type: 'textColor', value: (args as PptxCommandArgs['textColor']).color }); break;
          case 'alignment': operation = text({ type: 'align', value: (args as PptxCommandArgs['alignment']).value }); break;
          case 'bulletList': case 'numberedList': case 'listLevel': case 'lineSpacing': case 'spaceBefore': case 'spaceAfter': {
            const current = env.text && env.text !== 'unsupported' ? env.text : null;
            let properties: ParagraphPropertiesPatch;
            if (id === 'bulletList') {
              const bulletArgs = args as PptxCommandArgs['bulletList'];
              const bullet = bulletArgs === null ? current?.list?.kind === 'bullet' ? null : DEFAULT_BULLET : bulletArgs.bullet;
              properties = { bullet: bullet && { char: bullet.char, ...(bullet.font ? { font: bullet.font } : {}) } };
            } else if (id === 'numberedList') {
              const numberArgs = args as PptxCommandArgs['numberedList'];
              const scheme = numberArgs === null ? current?.list?.kind === 'number' ? null : DEFAULT_NUMBER_SCHEME : numberArgs.scheme;
              properties = { numbering: scheme ? { scheme, ...(numberArgs?.startAt ? { startAt: numberArgs.startAt } : {}) } : null };
            } else if (id === 'listLevel') {
              properties = { levelDelta: (args as PptxCommandArgs['listLevel']).direction === 'increase' ? 1 : -1 };
            } else if (id === 'lineSpacing') {
              properties = { lineSpacing: (args as PptxCommandArgs['lineSpacing']).value };
            } else if (id === 'spaceBefore') {
              properties = { spaceBeforePt: (args as PptxCommandArgs['spaceBefore']).points };
            } else {
              properties = { spaceAfterPt: (args as PptxCommandArgs['spaceAfter']).points };
            }
            operation = peerlessParagraphCommand(run.store, properties);
            break;
          }
          case 'highlight': {
            const color = (args as PptxCommandArgs['highlight']).color;
            operation = env.table?.cells ? cells({ highlight: color }) : peerlessHighlightCommand(run.store, color);
            break;
          }
          case 'link': operation = peerlessLinkCommand(run.store, (args as PptxCommandArgs['link']).target); break;
          default: return { ok: false, failure: commandReason('unsupported-command', env) };
        }
        const ack = await operation;
        run.require();
        const result = receipt(ack, env);
        if (result.ok) focus();
        return result;
      },
      chrome: () => ({ i18n, hiddenToolbarCommands: latestHiddenCommands.current }), focusEditor: focus,
    };
    return value;
  }, [run, tool, setTool, openPicture, openReplacement, startCrop, save, focus, i18n, zoom, setZoom, review, proposals, setReview, exportPng, t]);
  useLayoutEffect(() => {
    controller.attach(binding);
    return () => controller.detach(binding);
  }, [controller, binding]);
  useLayoutEffect(() => controller.refresh(), [controller, hiddenCommands, fontFamilies?.join('\n')]);
  useLayoutEffect(() => {
    if (!run) return;
    let previous = JSON.stringify(binding.environment(false));
    const refresh = () => {
      const next = JSON.stringify(binding.environment(false));
      if (previous === next) return;
      previous = next;
      controller.refresh();
    };
    const releases = [run.store.subscribeEditState(refresh), run.store.subscribePresentation(refresh),
      subscribePeerlessSlideSelection(run, refresh), subscribePeerlessMotion(run, refresh), subscribePeerlessComments(run, refresh)];
    return () => { for (const release of releases) release(); };
  }, [controller, run, binding]);
  return controller.store;
}
