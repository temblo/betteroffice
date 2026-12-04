import { presentationContexts } from '../wasm/presentationContext';
import type { PptxEditStep } from '../edits';
import type { ProposalEdit } from '../proposals';
import { presentationMetadata, type PresentationHandle } from '../wasm/loader';
import type { PresentationCommandMutation } from './commandProtocol';
import { findShape, findTopLevelShape } from './commandShapes';
import { prepareChart } from './commandCharts';
import { prepareMedia } from './commandMedia';
import { prepareTheme } from './commandThemes';
import { prepareCellsAndPictures } from './commandCells';
import { prepareDesign } from './commandDesign';
import { prepareMotion } from './commandMotion';
import type { ArrangeMode, ArrangeRelative, LineDraft, ShapeRect, ShapeSnapshot, ShapeStroke, ShapeTransformEntry, SlideSnapshot } from '../types';

export function prepareCommandOperation(handle: PresentationHandle, mutation: PresentationCommandMutation): (() => unknown) | null {
  if (!mutation || !Array.isArray(mutation.args) || mutation.args.length > (mutation.method === 'insertTableColumn' ? 6 : 5)) return null;
  const { method, args } = mutation;
  const snapshot = handle.snapshot();
  const text = (value: unknown, limit = 1e6): value is string => typeof value === 'string' && value.length <= limit &&
    !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value);
  const position = (value: unknown): value is { xEmu: number; yEmu: number } => Boolean(value && typeof value === 'object' &&
    ['xEmu', 'yEmu'].every((key) => Number.isSafeInteger((value as Record<string, unknown>)[key])));
  const commentDraft = (value: unknown) => Boolean(value && typeof value === 'object' &&
    text((value as Record<string, unknown>).author, 1024) && text((value as Record<string, unknown>).text) &&
    (value as { text: string }).text.length > 0 &&
    text((value as Record<string, unknown>).created, 128) && Number.isFinite(Date.parse((value as { created: string }).created)) &&
    ((value as { initials?: string }).initials === undefined || text((value as { initials: string }).initials, 128)));
  if (method === 'insertTableRow' || method === 'deleteTableRow' || method === 'insertTableColumn' || method === 'deleteTableColumn') {
    const insert = method === 'insertTableRow' || method === 'insertTableColumn';
    if (args.length < (insert ? 4 : 3) || args.length > (method === 'insertTableColumn' ? 6 : insert ? 5 : 3)) return null;
    const [slide, shape, index] = args;
    if (!text(slide, 1024) || !text(shape, 1024) || !Number.isSafeInteger(index) || index < 0) return null;
    const admitted = (position?: 'before' | 'after', cells?: readonly string[], width?: 'split' | 'copy') => {
      try { handle.checkTableEdit(method, slide, shape, index, position, cells, width); return true; }
      catch { return false; }
    };
    if (method === 'insertTableRow' || method === 'insertTableColumn') {
      const position = args[3];
      const cells = args[4];
      if (position !== 'before' && position !== 'after' || cells !== undefined && (!Array.isArray(cells) || cells.length > 1000 || cells.some(cell => !text(cell, 16000)))) return null;
      const width = args[5];
      if (width !== undefined && width !== 'split' && width !== 'copy') return null;
      if (method === 'insertTableColumn') {
        return admitted(position, cells, width) ? () => handle.insertTableColumn(slide, shape, index, position, cells, width) : null;
      }
      return admitted(position, cells) ? () => handle.insertTableRow(slide, shape, index, position, cells) : null;
    }
    return admitted() ? () => handle[method](slide, shape, index) : null;
  }
  if (method === 'setCommentFlavor') return ['legacy', 'modern'].includes(args[0]) && !snapshot.comments?.length ? () => handle.setCommentFlavor(args[0]) : null;
  if (method === 'replaceAllText') {
    const [query, replacement] = args;
    const valid = query && typeof query === 'object' && text(query.text, 4096) && query.text.length > 0 &&
      Object.keys(query).every((key) => ['text', 'matchCase', 'wholeWord', 'includeNotes'].includes(key)) &&
      ['matchCase', 'wholeWord', 'includeNotes'].every((key) =>
        (query as unknown as Record<string, unknown>)[key] === undefined || typeof (query as unknown as Record<string, unknown>)[key] === 'boolean') &&
      text(replacement, 65536) && !/[\r\n]/u.test(replacement) && !handle.masterView();
    return valid ? () => handle.replaceAllText(query, replacement) : null;
  }
  if (method === 'replyToComment' || method === 'setCommentStatus' || method === 'setCommentPosition' || method === 'removeComment' ||
    method === 'setCommentText') {
    const comment = snapshot.comments?.find((comment) => comment.id === args[0]);
    if (!comment) return null;
    switch (method) {
      case 'setCommentText': {
        const editor = args[2];
        const wrote = Boolean(editor && typeof editor === 'object' && text(editor.name, 1024) &&
          (editor.initials === undefined || text(editor.initials, 128)) && comment.author === editor.name &&
          comment.initials === (editor.initials ?? ''));
        return wrote && text(args[1]) && args[1].length > 0 ? () => handle.setCommentText(comment.id, args[1], editor) : null;
      }
      case 'replyToComment': return !comment.parentId && commentDraft(args[1]) ? () => handle.replyToComment(comment.id, args[1]) : null;
      case 'setCommentStatus': return snapshot.commentFlavor === 'modern' && typeof args[1] === 'boolean' ? () => handle.setCommentStatus(comment.id, args[1]) : null;
      case 'setCommentPosition': return !comment.parentId && position(args[1]) ? () => handle.setCommentPosition(comment.id, args[1]) : null;
      case 'removeComment': return () => handle.removeComment(comment.id);
    }
  }
  if (method === 'propose') {
    const [agent, note, edits] = args;
    if (!text(agent, 1024) || !agent.trim() || note !== null && !text(note) ||
      !Array.isArray(edits) || !edits.length || edits.length > 256) return null;
    try { if (JSON.stringify(edits).length > 1e6 + 4 * Math.ceil(8 * 1024 * 1024 / 3)) return null; }
    catch { return null; }
    if (handle.listProposals().length >= 64) return null;
    const fields = new Map<ProposalEdit['type'], readonly string[]>([
      ['addTextBox', ['ref', 'slideId', 'draft']],
      ['addShape', ['ref', 'slideId', 'draft']],
      ['addPicture', ['ref', 'slideId', 'draft']],
      ['removeShape', ['slideId', 'shapeId']],
      ['reorderShape', ['slideId', 'shapeId', 'to']],
      ['insertTableRow', ['slideId', 'shapeId', 'index', 'position', 'cells']],
      ['deleteTableRow', ['slideId', 'shapeId', 'index']],
      ['insertTableColumn', ['slideId', 'shapeId', 'index', 'position', 'cells', 'width']],
      ['deleteTableColumn', ['slideId', 'shapeId', 'index']],
      ['insertSlide', ['ref', 'afterSlideId', 'layoutPartPath']],
      ['duplicateSlide', ['ref', 'slideId', 'afterSlideId']],
      ['deleteSlide', ['slideId']],
      ['moveSlide', ['slideId', 'afterSlideId']],
      ['replaceText', ['storyId', 'start', 'end', 'text', 'style']],
      ['formatText', ['storyId', 'start', 'end', 'patch']],
      ['setParagraphAlignment', ['storyId', 'start', 'end', 'alignment']],
      ['setStoryParagraphs', ['storyId', 'paragraphs']],
      ['setShapeRect', ['slideId', 'shapeId', 'rect']],
      ['setShapeFill', ['slideId', 'shapeId', 'color']],
      ['setShapeStroke', ['slideId', 'shapeId', 'stroke']],
      ['setShapeAdjust', ['slideId', 'shapeId', 'adjustments']],
      ['setSlideLayout', ['slideId', 'layoutPartPath', 'mapping']],
      ['setSlideBackground', ['slideId', 'background']],
      ['setSlideNotes', ['slideId', 'text']],
    ]);
    const onlyKeys = (value: unknown, keys: readonly string[]) => Boolean(value && typeof value === 'object' &&
      !Array.isArray(value) && Object.keys(value).every((key) => keys.includes(key)));
    const validValues = (value: unknown, depth = 0): boolean => {
      if (typeof value === 'string') return text(value);
      if (typeof value === 'number') return Number.isFinite(value);
      return !value || typeof value !== 'object' || depth < 16 &&
        Object.entries(value).every(([key, entry]) => text(key) && validValues(entry, depth + 1));
    };
    const style = (value: unknown, extended = false) => {
      const keys = ['bold', 'italic', 'fontFamily', 'underline', 'strike', 'color', 'fontSizePt', 'spacingPt', 'baselinePct'];
      if (extended) keys.push('kernPt', 'caps');
      if (!onlyKeys(value, keys)) return false;
      return Object.entries(value as Record<string, unknown>).every(([key, entry]) => {
        if (entry === undefined || entry === null) return true;
        switch (key) {
          case 'bold':
          case 'italic': return typeof entry === 'boolean';
          case 'fontFamily': return text(entry);
          case 'strike': return typeof entry === 'string' && ['noStrike', 'sngStrike', 'dblStrike'].includes(entry);
          case 'underline': return typeof entry === 'string' && ['none', 'words', 'sng', 'dbl', 'heavy', 'dotted',
            'dottedHeavy', 'dash', 'dashHeavy', 'dashLong', 'dashLongHeavy', 'dotDash', 'dotDashHeavy',
            'dotDotDash', 'dotDotDashHeavy', 'wavy', 'wavyHeavy', 'wavyDbl'].includes(entry);
          case 'color': return typeof entry === 'string' && /^#?[0-9a-f]{6}$/i.test(entry);
          case 'fontSizePt': return typeof entry === 'number' && Number.isFinite(entry) && entry >= 1 && entry <= 4000;
          case 'spacingPt': return typeof entry === 'number' && Number.isFinite(entry) && Math.abs(entry) <= 4000;
          case 'baselinePct': return typeof entry === 'number' && Number.isFinite(entry) &&
            entry * 1000 >= -2147483648 && entry * 1000 <= 2147483647;
          case 'kernPt': return typeof entry === 'number' && Number.isFinite(entry) && entry >= 0 && entry <= 4000;
          case 'caps': return typeof entry === 'string' && ['none', 'small', 'all'].includes(entry);
          default: return false;
        }
      });
    };
    const content = handle.readContent();
    if (!content.ok) return null;
    const steps: PptxEditStep[] = [];
    const canonicalEdits: ProposalEdit[] = [];
    const staged = edits.some(edit => ['insertSlide', 'duplicateSlide', 'deleteSlide', 'moveSlide', 'addTextBox', 'addShape', 'addPicture', 'removeShape', 'reorderShape', 'setStoryParagraphs', 'setSlideLayout', 'setSlideBackground', 'insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn'].includes(edit?.type));
    for (const candidate of edits) {
      if (!candidate || typeof candidate !== 'object') return null;
      const keys = fields.get(candidate.type);
      if (!keys || !onlyKeys(candidate, ['type', ...keys])) return null;
      const source = candidate as unknown as Record<string, unknown>;
      const edit = Object.fromEntries(['type', ...keys].map((key) => [key, source[key]])) as ProposalEdit;
      const values = edit.type === 'addPicture' ? { ...edit, draft: { ...edit.draft, mediaBase64: undefined } } : edit;
      if (edit.type === 'addPicture' && !text(edit.draft?.mediaBase64, 4 * Math.ceil(8 * 1024 * 1024 / 3))) return null;
      if (!validValues(values) || edit.type === 'replaceText' && edit.style != null && !style(edit.style, true) ||
        edit.type === 'formatText' && !style(edit.patch) ||
        edit.type === 'setShapeRect' && !onlyKeys(edit.rect, ['x', 'y', 'width', 'height']) ||
        edit.type === 'setShapeStroke' && !onlyKeys(edit.stroke, ['color', 'widthPt'])) return null;
      canonicalEdits.push(edit);
      if (staged) continue;
      if ('storyId' in edit) {
        const story = content.stories.find((story) => story.storyId === edit.storyId);
        if (!story) return null;
        if (edit.type === 'setStoryParagraphs') return null;
        const target = { kind: 'range' as const, slideId: story.slideId, shapeId: story.shapeId, storyId: story.storyId, start: edit.start, end: edit.end };
        if (edit.type === 'replaceText') steps.push({ op: 'replaceText', target, text: edit.text });
        else if (edit.type === 'formatText') {
          const patch = Object.fromEntries(Object.entries(edit.patch).filter(([, value]) => value != null));
          edit.patch = patch;
          steps.push({ op: 'formatText', target, patch });
        } else if (edit.type === 'setParagraphAlignment') steps.push({ op: 'setParagraphAlignment', target, alignment: edit.alignment as 'l' | 'ctr' | 'r' | 'just' | null });
        else return null;
      } else {
        if (!['setShapeRect', 'setShapeFill', 'setShapeStroke', 'setShapeAdjust', 'setSlideNotes'].includes(edit.type)) return null;
        if (edit.type === 'addTextBox' || edit.type === 'addShape' || edit.type === 'addPicture' || edit.type === 'removeShape' || edit.type === 'reorderShape') return null;
        if (edit.type === 'setSlideLayout' || edit.type === 'setSlideBackground') return null;
        if (edit.type === 'insertTableRow' || edit.type === 'deleteTableRow' || edit.type === 'insertTableColumn' || edit.type === 'deleteTableColumn') return null;
        if (edit.type === 'insertSlide' || edit.type === 'duplicateSlide' || edit.type === 'deleteSlide' || edit.type === 'moveSlide') return null;
        const { type, ...fields } = edit;
        const { slideId, ...rest } = fields;
        const shapeId = 'shapeId' in rest ? rest.shapeId : undefined;
        if ('shapeId' in rest) delete (rest as { shapeId?: string }).shapeId;
        steps.push({ op: type, target: shapeId === undefined ? { slideId } : { slideId, shapeId }, ...rest } as PptxEditStep);
      }
    }
    if (JSON.stringify(canonicalEdits.map(edit => edit.type === 'addPicture'
      ? { ...edit, draft: { ...edit.draft, mediaBase64: undefined } } : edit)).length > 1e6) return null;
    if (staged) {
      const context = presentationContexts.get(handle);
      if (!context || typeof context.doc.validateProposalJson !== 'function') return null;
      try { context.jsonWasmCall(() => context.doc.validateProposalJson(JSON.stringify({ agentId: agent, note, edits: canonicalEdits }))); }
      catch { return null; }
      return () => handle.propose(agent, note, canonicalEdits);
    }
    const expectVersion = handle.version();
    try { if (!handle.validateEdits({ expectVersion, steps }).ok) return null; }
    catch (error) {
      if (error && typeof error === 'object' && 'name' in error && error.name === 'PptxEditDecodeError') return null;
      throw error;
    }
    return () => handle.propose(agent, note, canonicalEdits);
  }
  if (method === 'acceptProposal' || method === 'rejectProposal') {
    const proposal = handle.listProposals().find((proposal) => proposal.id === args[0]);
    if (!proposal) return null;
    if (method === 'rejectProposal') return () => handle.rejectProposal(proposal.id);
    if (args[1]?.force !== undefined && typeof args[1].force !== 'boolean' || proposal.staleTargets.length && !args[1]?.force) return null;
    try { handle.previewProposal(proposal.id); }
    catch { return null; }
    return () => handle.acceptProposal(proposal.id, args[1]);
  }
  if (method === 'insertSlide') {
    if (args.length < 1 || args.length > 3) return null;
    const [index, layout, options] = args;
    if (!Number.isSafeInteger(index) || index < 0 || index > snapshot.slides.length) return null;
    if (layout !== undefined) {
      if (typeof layout !== 'string') return null;
      let metadataLayouts: readonly { partPath: string }[] | undefined;
      try { metadataLayouts = presentationMetadata(handle).layouts; } catch {}
      const known = metadataLayouts?.length
        ? metadataLayouts.some((entry) => entry.partPath === layout)
        : snapshot.slides.some((slide) => slide.layoutPartPath === layout);
      if (!known) return null;
    }
    if (options !== undefined) {
      if (!options || typeof options !== 'object' || Array.isArray(options)) return null;
      const entries = Object.entries(options as Record<string, unknown>);
      if (entries.some(([key, value]) =>
        key !== 'instantiatePlaceholders' || value !== undefined && typeof value !== 'boolean')) {
        return null;
      }
    }
    return () => handle.insertSlide(index, layout, options);
  }
  if (method === 'moveSlides' || method === 'duplicateSlides' || method === 'deleteSlides') {
    const [ids, index] = args as unknown[];
    const live = new Set(snapshot.slides.map((slide) => slide.id));
    if (!Array.isArray(ids) || !ids.length || new Set(ids).size !== ids.length ||
      ids.some((id) => typeof id !== 'string' || !live.has(id))) return null;
    if (method === 'moveSlides') {
      const section = args[2];
      const sections = snapshot.sections ?? [];
      return (args.length === 2 || args.length === 3 && typeof section === 'string' &&
        sections.some((entry) => entry.id === section)) && Number.isSafeInteger(index) && (index as number) >= 0 &&
        (index as number) <= live.size - ids.length
        ? () => handle.moveSlides(ids, index as number, section as string | undefined) : null;
    }
    if (args.length !== 1) return null;
    if (method === 'deleteSlides') return ids.length < live.size ? () => handle.deleteSlides(ids) : null;
    return () => handle.duplicateSlides(ids);
  }
  const theme = prepareTheme(handle, mutation, text);
  if (theme !== undefined) return theme;
  const design = prepareDesign(handle, snapshot, mutation);
  if (design !== undefined) return design;
  const motion = prepareMotion(handle, snapshot, mutation);
  if (motion !== undefined) return motion;
  const slide = snapshot.slides.find((slide) => slide.id === args[0]);
  if (!slide) return null;
  if (method === 'setSlideNotes') return text(args[1]) ? () => handle.setSlideNotes(slide.id, args[1]) : null;
  if (method === 'addComment' || method === 'startCommentThread') {
    const draft = args[1];
    const coordinate = (value: unknown) => value === undefined || Number.isSafeInteger(value);
    const valid = commentDraft(draft) && coordinate(draft.xEmu) && coordinate(draft.yEmu) &&
      (draft.shapeId === undefined || typeof draft.shapeId === 'string' && findShape(slide.shapes, draft.shapeId) !== null) &&
      Object.keys(draft).every((key) => ['author', 'initials', 'text', 'created', 'xEmu', 'yEmu', 'shapeId'].includes(key));
    return valid ? () => method === 'addComment' ? handle.addComment(slide.id, draft) : handle.startCommentThread(slide.id, draft) : null;
  }
  if (method === 'deleteSlide') return () => handle.deleteSlide(slide.id);
  if (method === 'moveSlide') {
    const index = args[1];
    return Number.isSafeInteger(index) && index >= 0 && index < snapshot.slides.length ? () => handle.moveSlide(slide.id, index) : null;
  }
  if (method === 'duplicateSlide') {
    const index = args[1];
    return args.length === 2 && Number.isSafeInteger(index) && index >= 0 && index <= snapshot.slides.length
      ? () => handle.duplicateSlide(slide.id, index) : null;
  }
  const arranged = prepareArrangement(handle, slide, mutation, text);
  if (arranged !== undefined) return arranged;
  const cells = prepareCellsAndPictures(handle, slide, mutation, text);
  if (cells !== undefined) return cells;
  const chart = prepareChart(handle, slide, mutation, text);
  if (chart !== undefined) return chart;
  const media = prepareMedia(handle, slide, mutation, text);
  if (media !== undefined) return media;
  const shapeId = args[1];
  if (typeof shapeId !== 'string') return null;
  const styled = method === 'setShapeFill' || method === 'setShapeStroke' || method === 'setShapeAdjust';
  const shape = styled ? findShape(slide.shapes, shapeId) : findTopLevelShape(slide, shapeId);
  if (!shape || shape.id !== shapeId) return null;
  switch (method) {
    case 'setShapeFill': {
      const color = args[2];
      return shape.kind === 'shape' && (color === null || /^#[0-9a-f]{6}$/i.test(color)) ? () => handle.setShapeFill(slide.id, shape.id, color) : null;
    }
    case 'setShapeStroke': {
      const stroke = args[2];
      return shape.kind === 'shape' && validStroke(stroke) ? () => handle.setShapeStroke(slide.id, shape.id, stroke) : null;
    }
    case 'setShapeAdjust': {
      const adjustments = args[2];
      return shape.kind === 'shape' && adjustments && typeof adjustments === 'object' && !Array.isArray(adjustments) &&
        Object.keys(adjustments).length <= 64 && Object.entries(adjustments).every(([key, value]) =>
          /^[a-zA-Z][a-zA-Z0-9]*$/.test(key) && Number.isFinite(value) && Math.abs(value) <= 1e6)
        ? () => handle.setShapeAdjust(slide.id, shape.id, adjustments) : null;
    }
    case 'removeShape': return () => handle.removeShape(slide.id, shape.id);
    case 'bringShapeToFront': return () => handle.bringShapeToFront(slide.id, shape.id);
    case 'sendShapeToBack': return () => handle.sendShapeToBack(slide.id, shape.id);
    case 'bringShapeForward': return () => handle.bringShapeForward(slide.id, shape.id);
    case 'sendShapeBackward': return () => handle.sendShapeBackward(slide.id, shape.id);
    default: return null;
  }
}

const ARRANGE_MODES = new Set(['alignLeft', 'alignCenter', 'alignRight', 'alignTop', 'alignMiddle', 'alignBottom',
  'distributeHorizontally', 'distributeVertically']);
const LINE_DASHES = new Set(['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot',
  'sysDashDot', 'sysDashDotDot']);
const LINE_ENDS = new Set(['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow']);
const MAX_ARRANGED_SHAPES = 1000;

function plainObject(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

function validStroke(stroke: unknown): stroke is ShapeStroke {
  if (!plainObject(stroke, ['color', 'widthPt', 'dash', 'headEnd', 'tailEnd'])) return false;
  const { color, widthPt, dash, headEnd, tailEnd } = stroke;
  return (color === undefined || typeof color === 'string' && /^#[0-9a-f]{6}$/i.test(color)) &&
    (widthPt === undefined || typeof widthPt === 'number' && Number.isFinite(widthPt) && widthPt >= 0 && widthPt <= 1000) &&
    (dash === undefined || typeof dash === 'string' && LINE_DASHES.has(dash)) &&
    [headEnd, tailEnd].every((end) => end === undefined || typeof end === 'string' && LINE_ENDS.has(end));
}

function validPoint(value: unknown): value is { x: number; y: number } {
  return plainObject(value, ['x', 'y']) && Number.isSafeInteger(value.x) && Number.isSafeInteger(value.y);
}

function validRect(value: unknown): value is ShapeRect {
  return plainObject(value, ['x', 'y', 'width', 'height']) &&
    ['x', 'y', 'width', 'height'].every((key) => Number.isSafeInteger(value[key])) &&
    (value.width as number) >= 0 && (value.height as number) >= 0;
}

/** The invocation of an arrangement method, `null` for a refused one, `undefined` for other methods. */
function prepareArrangement(handle: PresentationHandle, slide: SlideSnapshot, mutation: PresentationCommandMutation,
  text: (value: unknown, limit?: number) => value is string): (() => unknown) | null | undefined {
  const { method, args } = mutation;
  const ids = (value: unknown, topLevel: boolean): value is string[] => Array.isArray(value) && value.length > 0 &&
    value.length <= MAX_ARRANGED_SHAPES && new Set(value).size === value.length &&
    value.every((id) => typeof id === 'string' && (topLevel ? slide.shapes.some((shape) => shape.id === id)
      : findShape(slide.shapes, id) !== null));
  const top = (id: string) => slide.shapes.find((shape) => shape.id === id)!;
  switch (method) {
    case 'setShapeTransforms': {
      const entries: unknown = args[1];
      if (args.length !== 2 || !Array.isArray(entries) ||
        !ids(entries.map((entry: { shapeId?: unknown }) => entry?.shapeId), false)) return null;
      const valid = entries.every((entry) => plainObject(entry, ['shapeId', 'rect', 'rotationDeg', 'flipH', 'flipV', 'aspectRatioLocked']) &&
        (entry.rect === undefined || validRect(entry.rect)) &&
        (entry.rotationDeg === undefined || typeof entry.rotationDeg === 'number' && Number.isFinite(entry.rotationDeg)) &&
        ['flipH', 'flipV', 'aspectRatioLocked'].every((key) => entry[key] === undefined || typeof entry[key] === 'boolean'));
      return valid ? () => handle.setShapeTransforms(slide.id, entries as ShapeTransformEntry[]) : null;
    }
    case 'arrangeShapes': {
      const [, shapeIds, mode, relative] = args as unknown[];
      if (args.length < 3 || args.length > 4 || !ids(shapeIds, true) || typeof mode !== 'string' || !ARRANGE_MODES.has(mode) ||
        relative !== undefined && relative !== 'slide' && relative !== 'selection') return null;
      const against = relative ?? (shapeIds.length === 1 ? 'slide' : 'selection');
      if (mode.startsWith('distribute') && against === 'selection' && shapeIds.length < 3) return null;
      return () => handle.arrangeShapes(slide.id, shapeIds, mode as ArrangeMode, relative as ArrangeRelative | undefined);
    }
    case 'groupShapes': {
      const shapeIds: unknown = args[1];
      if (args.length !== 2 || !ids(shapeIds, true) || shapeIds.length < 2 ||
        shapeIds.some((id) => !groupable(top(id)))) return null;
      return () => handle.groupShapes(slide.id, shapeIds);
    }
    case 'ungroupShapes': {
      const shapeIds: unknown = args[1];
      return args.length === 2 && ids(shapeIds, true) && shapeIds.every((id) => top(id).kind === 'group')
        ? () => handle.ungroupShapes(slide.id, shapeIds) : null;
    }
    case 'removeShapes': {
      const shapeIds: unknown = args[1];
      return args.length === 2 && ids(shapeIds, false) ? () => handle.removeShapes(slide.id, shapeIds) : null;
    }
    case 'duplicateShapes': {
      const [, shapeIds, dx, dy] = args as unknown[];
      return args.length === 4 && ids(shapeIds, true) && Number.isSafeInteger(dx) && Number.isSafeInteger(dy)
        ? () => handle.duplicateShapes(slide.id, shapeIds, dx as number, dy as number) : null;
    }
    case 'addLine': {
      const draft: unknown = args[1];
      if (args.length !== 2 || !plainObject(draft, ['name', 'start', 'end', 'stroke']) || !text(draft.name, 1024) ||
        !validPoint(draft.start) || !validPoint(draft.end) || draft.start.x === draft.end.x && draft.start.y === draft.end.y ||
        draft.stroke !== undefined && !validStroke(draft.stroke)) return null;
      return () => handle.addLine(slide.id, draft as unknown as LineDraft);
    }
    default: return undefined;
  }
}

/** Whether PowerPoint lets the shape join a group: not a placeholder or a table. */
export function groupable(shape: ShapeSnapshot): boolean {
  return !shape.placeholder && !(shape.kind === 'graphicFrame' && (shape.graphic as { type?: string } | null)?.type === 'table');
}
