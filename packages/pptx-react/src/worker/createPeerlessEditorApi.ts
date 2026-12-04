import { PRESENTATION_COMMAND_MUTATIONS, hitGeometry, indexGeometry, PptxWorkerUnsupportedError } from '@betteroffice/pptx/worker';
import type { AnimationSnapshot, BuiltinTheme, ChartDataSnapshot, ChartTable, DeckTheme, MediaOptionsPatch, MediaSnapshot,
  PptxEditRefusal, ShapeRect, ThemeColorSlot,
  ThemeDefinition, ThemeFontSlot, PptxFontFace, PptxTextQuery, PptxTextQueryMatch,
  PptxTextQueryResult } from '@betteroffice/pptx';
import { loadPeerlessComments, setPeerlessCommentSelection } from './peerlessComments';
import type {
  PresentationCommandAccessMethods, PresentationCommandMutationMethods, PresentationCommandMutation,
  PresentationCommandAccessMethod,
} from '@betteroffice/pptx/worker';
import { invokePeerless } from './peerlessObjectCommands';
import { bytesToBase64 } from './peerlessCellCommands';
import { peerlessGestureActive } from './peerlessViewStore';
import { loadPeerlessSlideMotion } from './peerlessMotion';
import { peerlessSlideshowApi, type PptxSlideshow } from './peerlessSlideshow';
import { PptxCommandAdmissionError } from '../commands/createPptxCommandStore';
import type { PptxCommandStore } from '../commands/types';
import type { PptxPointPosition } from '../PptxEditor';
import type { PptxWorkerEditorApi } from './createWorkerEditorApi';
import type { PeerlessPresentation } from './usePeerlessPresentation';
import type { PeerlessHostView, PptxView } from './peerlessHostView';
import { LEGACY_SYNC_API } from '../runtimeOptions';
import { slideGroupRefusal } from '../slideGroups';

type AsyncOperations = Pick<PptxWorkerEditorApi,
  'getPositionAtPoint' | 'clearSelection' | 'selectText' | 'goToSlide' | 'refresh' | 'refreshProposals'>;

export type PptxAsyncEditorAccess = {
  [K in PresentationCommandAccessMethod]: (...args: Parameters<PresentationCommandAccessMethods[K]>) => Promise<ReturnType<PresentationCommandAccessMethods[K]>>;
} & { [K in keyof PresentationCommandMutationMethods]: (...args: Parameters<PresentationCommandMutationMethods[K]>) => Promise<ReturnType<PresentationCommandMutationMethods[K]>>
} & Pick<PptxWorkerEditorApi, 'version' | 'readContent' | 'findText' | 'validateEdits' | 'applyEdits'> & {
  registerFont(face: PptxFontFace): Promise<number>;
  registerFallbackFont(face: PptxFontFace): Promise<number>;
};

export type PptxAsyncEditorApi = Omit<PptxWorkerEditorApi,
  'handle' | 'save' | 'saveAsync' | 'handleAsync' | 'recoverySave' | keyof AsyncOperations> & {
  [K in keyof AsyncOperations]: (...args: Parameters<AsyncOperations[K]>) => Promise<ReturnType<AsyncOperations[K]>>;
} & Pick<PptxAsyncEditorAccess, 'exportStructured' | 'exportMarkdown'> & {
  handleAsync(): Promise<PptxAsyncEditorAccess>;
  /** Flushes pending input, serializes the presentation to .pptx bytes and hands them to onSave. Does not download. */
  save(): Promise<Uint8Array>;
  /** @deprecated Use {@link save}, which is async on the default editor. */
  saveAsync(): Promise<Uint8Array>;
  /** `unrecoveredIntents` lists edits made just before the failure that recovery left out because their outcome is unknown. */
  recoverySave(): Promise<{ bytes: Uint8Array; recovery: true; throughSeq: number; version: string;
    unrecoveredIntents?: { seq: number; kind: string; reason: 'unknown-outcome' }[] }>;
  /**
   * The slides, the active slide, the selection, the notes and who is where, for chrome a host
   * draws itself. Works while `readOnly`.
   * @experimental
   */
  readonly view: PptxView;
  /**
   * The slideshow, for a presenter view a host draws: its place, stepping through effects and
   * slides, and playing or painting slides into canvases of any same-origin window. The Present
   * button's slideshow is the same one, so a host drives it too.
   * @experimental
   */
  readonly slideshow: PptxSlideshow;
  /**
   * Paints a slide into `canvas` at `cssWidth` CSS pixels wide and the device pixel ratio, from the
   * thumbnails the editor keeps, fetching one the editor does not have yet. Slides off the stage
   * paint too. Resolves without painting when the slide was deleted, or when a later paint on the
   * same canvas replaced this one.
   * @experimental
   */
  paintThumbnail(slideId: string, canvas: HTMLCanvasElement, cssWidth: number): Promise<void>;
  /**
   * Paints a slide layout, as the master view draws it, into `canvas` at `cssWidth` CSS pixels wide,
   * for a layout picker. Rejects with `invalid-arguments` for a part that is not a layout of the deck.
   * @experimental
   */
  paintLayout(layoutPartPath: string, canvas: HTMLCanvasElement, cssWidth: number): Promise<void>;
  /**
   * Tells the editor which slides the host's strip selects, in order; the slide commands (layout,
   * background, hide, sections) act on them, and on the current slide while none is selected.
   * `view.getSnapshot().selectedSlideIds` reports them.
   * @experimental
   */
  selectSlides(slideIds: readonly string[]): void;
  /**
   * Selects an effect of the active slide, as an animation pane does, so the animation commands act
   * on it; `null` clears it. `view.getSnapshot().selectedAnimationId` reports it while it stays on
   * the active slide.
   * @experimental
   */
  selectAnimation(animationId: string | null): void;
  /**
   * A slide's effects in the order they play, as an animation pane lists them; `view` reports the
   * active slide's.
   * @experimental
   */
  slideAnimations(slideId: string): Promise<AnimationSnapshot[]>;
  /**
   * Goes to the slide and selects the shapes, the first leading; an empty list clears the selection.
   * Shapes selected together share a parent: the slide, or one group. Repeated ids reject with
   * `invalid-arguments`.
   * @experimental
   */
  selectShapes(slideId: string, shapeIds: readonly string[]): Promise<void>;
  /**
   * Moves the slides as one block, in deck order, so the first lands at `toIndex` of the resulting
   * deck. One change and one undo step. Slides that no longer exist reject with `target-changed`.
   * With `sectionId` they land in that section, `toIndex` lying within it once they have left
   * their places, its start included, so a drop can open a later section or fill an empty one; a
   * section that no longer exists rejects with `target-changed`, an index outside it with
   * `invalid-arguments`. Without it the slides join the section of the slide before them.
   * @experimental
   */
  moveSlides(slideIds: readonly string[], toIndex: number, sectionId?: string): Promise<void>;
  /**
   * Copies the slides, in deck order, right after the last of them, and shows the first copy.
   * One change and one undo step. Resolves the copies' ids.
   * @experimental
   */
  duplicateSlides(slideIds: readonly string[]): Promise<string[]>;
  /**
   * Deletes the slides. One change and one undo step. Refuses to delete every slide with `last-slide`.
   * @experimental
   */
  deleteSlides(slideIds: readonly string[]): Promise<void>;
  /**
   * Sets a slide's speaker notes; empty text clears them.
   * @experimental
   */
  setSlideNotes(slideId: string, text: string): Promise<void>;
  /**
   * Selects a comment thread or reply, as a Comments pane does: goes to its slide and highlights
   * its pin, and the comment commands act on it. `null` clears the selection. A comment that no
   * longer exists, or whose slide the editor cannot show, rejects with `target-changed` and leaves
   * the selection as it was.
   * @experimental
   */
  selectComment(commentId: string | null): Promise<void>;
  /**
   * Every occurrence of `query` in the slides' text, tables and notes, as a find dialog lists
   * them, at most `limit` (10,000 by default and at most). Works while `readOnly`. Ignores case
   * unless `query.matchCase` is true, unlike `findText` and the `search` targets of `applyEdits`,
   * which match case unless `matchCase` is false.
   * @experimental
   */
  findAll(query: PptxTextQuery, options?: { limit?: number }): Promise<PptxTextQueryResult>;
  /**
   * Goes to a match's slide and selects its text; a match in the notes goes to its slide, whose
   * notes the host draws. Resolves false when the slide or its text is gone.
   * @experimental
   */
  selectMatch(match: PptxTextQueryMatch): Promise<boolean>;
  /**
   * A chart's data as a table, where its workbook lives (`embedded` in the file, `linked` outside
   * it, or `none`) and `refusal` when the data cannot be edited. Works while `readOnly`. A shape
   * that is not a chart rejects with `invalid-arguments`.
   * @experimental
   */
  chartData(slideId: string, shapeId: string): Promise<ChartDataSnapshot>;
  /**
   * Replaces a chart's data with `table` as one change and one undo step: the chart's caches and,
   * when the file holds its workbook, the workbook at save; a linked workbook is left alone. Series
   * keep the formatting of the series their `source` names; new ones copy the series before them.
   * A chart whose data cannot be edited, or a table past the limits, rejects with
   * `invalid-arguments`.
   * @experimental
   */
  setChartData(slideId: string, shapeId: string, table: ChartTable): Promise<void>;
  /**
   * The deck's theme as its first master uses it: name, colours by slot and fonts. Works while
   * `readOnly`.
   * @experimental
   */
  theme(): Promise<DeckTheme>;
  /**
   * The themes the editor ships, with preview colours; their localized names are the `theme`
   * command's option labels and the `themes.<id>` translations.
   * @experimental
   */
  builtinThemes(): Promise<BuiltinTheme[]>;
  /**
   * The theme of a deck or template's first master, from its `.pptx` or `.potx` bytes. Bytes that
   * are not a presentation reject with `invalid-arguments`.
   * @experimental
   */
  themeFromFile(bytes: Uint8Array): Promise<ThemeDefinition>;
  /**
   * Gives every master a theme's colours, fonts and name as one change and one undo step: a
   * built-in theme by id, or a whole theme such as `themeFromFile` reads. Shapes and text that
   * take theirs from the theme follow. A theme the engine refuses rejects with `invalid-arguments`.
   * @experimental
   */
  applyTheme(theme: { builtin: string } | ThemeDefinition): Promise<void>;
  /**
   * Sets one colour of the deck's theme, as `#RRGGBB`. One change.
   * @experimental
   */
  setThemeColor(slot: ThemeColorSlot, color: string): Promise<void>;
  /**
   * Sets the theme's heading (`major`) or body (`minor`) typeface. One change.
   * @experimental
   */
  setThemeFont(slot: ThemeFontSlot, typeface: string): Promise<void>;
  /**
   * Inserts a video or audio file on a slide, the current one by default, as a picture that plays
   * it: MP4, WebM, M4V or MOV video, or MP3, M4A, WAV or Ogg audio, of at most `MAX_MEDIA_BYTES`
   * (32 MiB), which the file then holds. `poster` is the image it shows while it does not play (a
   * neutral frame with a play or sound glyph when absent); without `rect` it is centered, at the
   * poster's proportions for a video. One change; resolves the new shape's id. Types the editor
   * does not add and files too large reject with `invalid-arguments`.
   * @experimental
   */
  insertMedia(media: PptxMediaFile, slideId?: string): Promise<string>;
  /**
   * Changes how the slideshow plays a media shape: on a click on it or with the slide, looping,
   * hidden while stopped, its volume and mute, and milliseconds trimmed from its start and end.
   * One change. A shape that plays no media rejects with `invalid-arguments`.
   * @experimental
   */
  setMediaOptions(slideId: string, shapeId: string, options: MediaOptionsPatch): Promise<void>;
  /**
   * A media shape's file, how it plays and its bytes, for a player a host draws. Rejects with
   * `invalid-arguments` for a shape that plays no media and with `media-unavailable` when the session
   * does not hold the bytes, as for a file linked outside the deck.
   * @experimental
   */
  mediaFile(slideId: string, shapeId: string): Promise<{ media: MediaSnapshot; bytes: Uint8Array }>;
};

/**
 * A video or audio file to insert, and what it shows and how it plays.
 * @experimental
 */
export interface PptxMediaFile {
  bytes: Uint8Array | ArrayBuffer;
  contentType: string;
  poster?: { bytes: Uint8Array | ArrayBuffer; contentType: string };
  name?: string;
  /** EMU. */
  rect?: ShapeRect;
  options?: MediaOptionsPatch;
  durationMs?: number;
}

const caller = { reportRefusal: false } as const;

function unsupported(operation: string): never {
  throw new PptxWorkerUnsupportedError(operation);
}

export function peerlessPositionAtPoint(run: PeerlessPresentation, canvas: HTMLCanvasElement,
  clientX: number, clientY: number): PptxPointPosition | null {
  run.require();
  const bounds = canvas.getBoundingClientRect();
  if (!bounds.width || !bounds.height || clientX < bounds.left || clientX > bounds.right ||
    clientY < bounds.top || clientY > bounds.bottom) return null;
  const frame = run.getVisualSnapshot()?.view.confirmed;
  if (!frame) return null;
  const point = { x: (clientX - bounds.left) * frame.displayList.width / bounds.width,
    y: (clientY - bounds.top) * frame.displayList.height / bounds.height };
  const hit = hitGeometry(indexGeometry(frame.displayList), point);
  return hit ? { ...hit, slide: frame.frame.slideIndex + 1, slideId: frame.frame.slideId } : null;
}

export function notifyingSaveApi(api: PptxAsyncEditorApi, saved: (bytes: Uint8Array) => void): PptxAsyncEditorApi {
  const save = async () => { const bytes = await api.save(); saved(bytes); return bytes; };
  const descriptors = Object.getOwnPropertyDescriptors(api);
  return Object.defineProperties({}, {
    ...descriptors,
    save: { ...descriptors.save, value: save },
    saveAsync: { ...descriptors.saveAsync, value: save },
  }) as PptxAsyncEditorApi;
}

export function createPeerlessEditorApi(run: PeerlessPresentation, canvas: HTMLCanvasElement,
  focus: () => void, allowsSelection: () => boolean, commands?: PptxCommandStore, host?: PeerlessHostView): PptxAsyncEditorApi {
  function admit(): void {
    run.require();
    if (peerlessGestureActive(run.store)) throw new PptxCommandAdmissionError('gesture-active');
  }
  async function fenced<T>(operation: () => Promise<T>): Promise<T> {
    admit();
    await run.store.fence();
    admit();
    const result = await operation();
    run.require();
    return result;
  }
  async function installed(): Promise<void> { run.require(); await run.ready; run.require(); }
  const read = <K extends PresentationCommandAccessMethod>(method: K, ...args: Parameters<PresentationCommandAccessMethods[K]>) =>
    fenced(() => run.client.access?.(method, ...args) ?? Promise.reject(new PptxWorkerUnsupportedError(method)));
  const register = async (face: PptxFontFace, fallback: boolean): Promise<number> => {
    admit();
    const operation = run.store.dispatch({ kind: 'registerFont', payload: { font: { ...face, bytes: face.bytes.slice().buffer },
      fallback, inputTime: performance.now(), undoGroup: 'font' } }, caller);
    await run.installFont(face);
    const ack = await operation;
    run.require();
    if (ack.fontId === undefined) throw new Error(ack.outcomes[0]?.reason ?? 'Font registration refused');
    await run.client.flush();
    await installed();
    return ack.fontId;
  };
  const navigate = async (slide: number): Promise<boolean> => {
    admit();
    if (!Number.isSafeInteger(slide) || slide < 1 || slide > run.client.state.slides.length) return false;
    const slideId = run.client.state.slides[slide - 1]!.id;
    const ack = await run.store.dispatch({ kind: 'activateSlide', payload: { slideId } }, caller);
    await installed();
    return !ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled') &&
      run.store.getSnapshot().confirmed?.frame.slideId === slideId;
  };
  const selectShapes = async (slideId: string, shapeIds: readonly string[]): Promise<void> => {
    run.require();
    if (typeof slideId !== 'string' || !Array.isArray(shapeIds) || shapeIds.length > 1000 ||
      shapeIds.some((id) => typeof id !== 'string') || new Set(shapeIds).size !== shapeIds.length) {
      throw new PptxCommandAdmissionError('invalid-arguments');
    }
    if (!allowsSelection()) throw new PptxCommandAdmissionError('read-only');
    admit();
    if (!run.client.state.slides.some((slide) => slide.id === slideId)) throw new PptxCommandAdmissionError('target-changed');
    if (run.store.getSnapshot().confirmed?.frame.slideId !== slideId) {
      const ack = await run.store.dispatch({ kind: 'activateSlide', payload: { slideId } }, caller);
      if (ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled')) {
        throw new PptxCommandAdmissionError('target-changed');
      }
    }
    await run.client.flush();
    await installed();
    const confirmed = run.store.getSnapshot().confirmed;
    if (confirmed?.frame.slideId !== slideId) throw new PptxCommandAdmissionError('target-changed');
    const shapeId = shapeIds[0];
    const { slideRevision, coversThroughSeq, documentEpoch, incarnation } = confirmed.frame;
    const frame = { slideId, slideRevision, coversThroughSeq, documentEpoch, incarnation };
    const ack = await run.store.dispatch(shapeId === undefined
      ? { kind: 'setSelection', payload: { selection: null, inputTime: performance.now(), undoGroup: 'selection' } }
      : { kind: 'selectObject', payload: { frame, ...(shapeIds.length > 1 ? { shapeIds: [...shapeIds] } : { shapeId }),
        inputTime: performance.now(), undoGroup: 'selection' } }, caller);
    run.require();
    const selected = ack.selection?.kind === 'object'
      ? ack.selection.members?.map((member) => member.shapeId) ?? [ack.selection.shapeId] : [];
    if (ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled') ||
      shapeId !== undefined && (selected.length !== shapeIds.length || shapeIds.some((id) => !selected.includes(id)))) {
      throw new PptxCommandAdmissionError('target-changed');
    }
    await installed();
  };
  const slideGroup = async <T>(action: 'move' | 'duplicate' | 'delete', slideIds: readonly string[],
    operation: () => Promise<T>, toIndex?: number, sectionId?: string): Promise<T> => {
    run.require();
    const refusal = () => slideGroupRefusal(run.client.state.slides.map((slide) => slide.id), slideIds, action, toIndex,
      { id: sectionId, sections: run.client.state.sections ?? [] });
    const code = refusal();
    if (code) throw new PptxCommandAdmissionError(code);
    try { return await operation(); }
    catch (error) {
      const late = error instanceof PptxCommandAdmissionError && error.code === 'invalid-arguments' ? refusal() : null;
      throw late ? new PptxCommandAdmissionError(late) : error;
    }
  };
  let slideshow: PptxSlideshow | null = null;
  const api: PptxAsyncEditorApi = {
    get view() { run.require(); return host ?? unsupported('view'); },
    get slideshow() { run.require(); return slideshow ??= peerlessSlideshowApi(run); },
    paintThumbnail: (slideId, target, cssWidth) => host ? host.paintThumbnail(slideId, target, cssWidth)
      : Promise.reject(new PptxWorkerUnsupportedError('paintThumbnail')),
    paintLayout: (layoutPartPath, target, cssWidth) => host ? host.paintLayout(layoutPartPath, target, cssWidth)
      : Promise.reject(new PptxWorkerUnsupportedError('paintLayout')),
    selectSlides: (slideIds) => host ? host.selectSlides(slideIds) : unsupported('selectSlides'),
    selectAnimation: (animationId) => host ? host.selectAnimation(animationId) : unsupported('selectAnimation'),
    slideAnimations: async (slideId) => {
      run.require();
      if (typeof slideId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
      if (!run.client.state.slides.some((slide) => slide.id === slideId)) throw new PptxCommandAdmissionError('target-changed');
      return [...(await loadPeerlessSlideMotion(run, slideId)).animations ?? []];
    },
    selectShapes,
    moveSlides: (slideIds, toIndex, sectionId) => slideGroup('move', slideIds, async () => {
      await (sectionId === undefined ? mutations.moveSlides(slideIds, toIndex) : mutations.moveSlides(slideIds, toIndex, sectionId));
    }, toIndex, sectionId),
    duplicateSlides: (slideIds) => slideGroup('duplicate', slideIds, async () =>
      (await mutations.duplicateSlides(slideIds)).map((receipt) => receipt.slideId)),
    deleteSlides: (slideIds) => slideGroup('delete', slideIds, async () => { await mutations.deleteSlides(slideIds); }),
    setSlideNotes: (slideId, text) => mutations.setSlideNotes(slideId, text),
    selectComment: async (commentId) => {
      run.require();
      if (commentId !== null && typeof commentId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
      if (commentId === null) { setPeerlessCommentSelection(run, null); return; }
      const threads = await loadPeerlessComments(run);
      run.require();
      const thread = threads.find((entry) => entry.id === commentId || entry.replies.some((reply) => reply.id === commentId));
      if (!thread) throw new PptxCommandAdmissionError('target-changed');
      if (run.store.getSnapshot().confirmed?.frame.slideId !== thread.slideId) {
        const index = run.client.state.slides.findIndex((slide) => slide.id === thread.slideId);
        if (index < 0 || !await navigate(index + 1)) throw new PptxCommandAdmissionError('target-changed');
        run.require();
      }
      setPeerlessCommentSelection(run, commentId);
    },
    findAll: (query, options) => read('findAllText', query, options),
    chartData: async (slideId, shapeId) => {
      if (typeof slideId !== 'string' || typeof shapeId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
      try { return await read('chartData', slideId, shapeId); }
      catch (error) {
        run.require();
        throw error instanceof PptxCommandAdmissionError ? error : new PptxCommandAdmissionError('invalid-arguments');
      }
    },
    setChartData: async (slideId, shapeId, table) => { await mutations.setChartData(slideId, shapeId, table); },
    insertMedia: async (media, slideId) => {
      run.require();
      if (!media || typeof media !== 'object' || typeof media.contentType !== 'string' ||
        !(media.bytes instanceof Uint8Array || media.bytes instanceof ArrayBuffer)) {
        throw new PptxCommandAdmissionError('invalid-arguments');
      }
      const target = slideId ?? run.store.getSnapshot().confirmed?.frame.slideId ?? run.client.state.slides[0]?.id;
      if (!target || !run.client.state.slides.some((slide) => slide.id === target)) {
        throw new PptxCommandAdmissionError('target-changed');
      }
      const buffer = (bytes: Uint8Array | ArrayBuffer) => bytes instanceof ArrayBuffer ? bytes
        : bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
      const receipt = await mutations.addMedia(target, {
        contentType: media.contentType.toLowerCase(), mediaBase64: bytesToBase64(buffer(media.bytes)),
        ...(media.poster ? { poster: { contentType: media.poster.contentType === 'image/jpg' ? 'image/jpeg'
          : media.poster.contentType, mediaBase64: bytesToBase64(buffer(media.poster.bytes)) } } : {}),
        ...(media.name !== undefined ? { name: media.name } : {}),
        ...(media.rect ? { rect: media.rect } : {}),
        ...(media.options ? { options: media.options } : {}),
        ...(media.durationMs !== undefined ? { durationMs: media.durationMs } : {}),
      });
      return (receipt as { shapeId: string }).shapeId;
    },
    setMediaOptions: async (slideId, shapeId, options) => { await mutations.setMediaOptions(slideId, shapeId, options); },
    mediaFile: async (slideId, shapeId) => {
      if (typeof slideId !== 'string' || typeof shapeId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
      let media: MediaSnapshot;
      try { media = await read('shapeMedia', slideId, shapeId); }
      catch (error) {
        run.require();
        throw error instanceof PptxCommandAdmissionError ? error : new PptxCommandAdmissionError('invalid-arguments');
      }
      if (!media.asset) throw new PptxCommandAdmissionError('media-unavailable');
      try { return { media, bytes: await read('mediaFile', media.asset) }; }
      catch (error) {
        run.require();
        throw error instanceof PptxCommandAdmissionError ? error : new PptxCommandAdmissionError('media-unavailable');
      }
    },
    theme: () => read('theme'),
    builtinThemes: () => read('builtinThemes'),
    themeFromFile: async (bytes) => {
      if (!(bytes instanceof Uint8Array)) throw new PptxCommandAdmissionError('invalid-arguments');
      try { return await read('themeFromFile', bytes); }
      catch (error) {
        run.require();
        throw error instanceof PptxCommandAdmissionError ? error : new PptxCommandAdmissionError('invalid-arguments');
      }
    },
    applyTheme: async (theme) => {
      if (theme && typeof theme === 'object' && 'builtin' in theme) await mutations.applyBuiltinTheme(theme.builtin);
      else await mutations.applyTheme(theme);
    },
    setThemeColor: async (slot, color) => { await mutations.setThemeColor(slot, color); },
    setThemeFont: async (slot, typeface) => { await mutations.setThemeFont(slot, typeface); },
    selectMatch: async (match) => {
      run.require();
      if (!match || typeof match.slideId !== 'string') throw new PptxCommandAdmissionError('invalid-arguments');
      const index = run.client.state.slides.findIndex((slide) => slide.id === match.slideId);
      if (index < 0) return false;
      if (match.shapeId === undefined || match.storyId === undefined) {
        return run.store.getSnapshot().confirmed?.frame.slideId === match.slideId || navigate(index + 1);
      }
      if (run.store.getSnapshot().confirmed?.frame.slideId !== match.slideId && !await navigate(index + 1)) return false;
      return api.selectText({ slide: index + 1, shapeId: match.shapeId, storyId: match.storyId,
        start: match.start, end: match.end });
    },
    get commands() { run.require(); return commands ?? unsupported('commands'); },
    get hydrated() { run.require(); return run.hydrated; },
    get failure() { return run.failure; },
    save: () => fenced(() => run.client.save()),
    saveAsync: () => api.save(),
    recoverySave: () => run.recover(),
    whenHydrated: installed,
    handleAsync: async () => { await installed(); return access; },
    flushPendingInput: () => fenced(async () => { await run.client.flush(); await installed(); }),
    version: () => fenced(async () => (await run.client.flush()).version),
    readContent: (request) => fenced(async () => (await run.client.read(request)).result),
    findText: (request) => read('findText', request),
    exportStructured: (options) => read('exportStructured', options),
    exportMarkdown: (options) => read('exportMarkdown', options),
    validateEdits: (request) => read('validateEdits', request),
    applyEdits: async (request) => {
      admit();
      if (run.store.getSnapshot().editState.readOnly) {
        const ack = await fenced(() => run.client.flush());
        return { ok: false, version: ack.version,
          failure: { code: 'read-only', message: 'The editor is read-only' } } satisfies PptxEditRefusal;
      }
      const ack = await run.store.dispatch({ kind: 'applyEdits', payload: { request, inputTime: performance.now(), undoGroup: 'batch' } }, caller);
      run.require();
      await installed();
      return ack.editResult ?? { ok: false, version: ack.version, failure: {
        code: ack.outcomes[0]?.reason === 'read-only' ? 'read-only' : 'invalid-step',
        message: ack.outcomes[0]?.reason ?? 'Edit batch refused' } } satisfies PptxEditRefusal;
    },
    selectText: async (target) => {
      if (!allowsSelection()) { run.require(); return false; }
      admit();
      if (!Number.isSafeInteger(target.slide) || target.slide < 1 || target.slide > run.client.state.slides.length) return false;
      const slideId = run.client.state.slides[target.slide - 1]!.id;
      const ack = await run.store.dispatch({ kind: 'setSelection', payload: { selection: { slideId,
        shapeId: target.shapeId, storyId: target.storyId, anchor: target.start, focus: target.end, affinity: 'downstream' },
        inputTime: performance.now(), undoGroup: 'selection' } }, caller);
      await installed();
      return allowsSelection() && !ack.outcomes.some((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled');
    },
    goToSlide: navigate, goToSlideAsync: navigate,
    refresh: () => fenced(async () => { await run.client.flush(); await installed(); }),
    refreshProposals: async () => { await read('listProposals'); },
    clearSelection: async () => {
      admit();
      await run.store.dispatch({ kind: 'setSelection', payload: { selection: null,
        inputTime: performance.now(), undoGroup: 'selection' } });
      await installed();
    },
    focus() { run.require(); focus(); },
    getPositionAtPoint: (clientX, clientY) => fenced(async () => {
      await installed(); return peerlessPositionAtPoint(run, canvas, clientX, clientY);
    }),
  };
  const mutations = Object.fromEntries(PRESENTATION_COMMAND_MUTATIONS.map((method) => [method, async (...args: unknown[]) => {
    admit();
    const ack = await invokePeerless(run, { method, args } as PresentationCommandMutation, caller);
    run.require();
    const refused = ack.outcomes.find((outcome) => outcome.status === 'refused' || outcome.status === 'cancelled');
    if (refused) {
      throw new PptxCommandAdmissionError(refused.reason === 'invalid-payload' ? 'invalid-arguments'
        : refused.reason === 'read-only' ? 'read-only' : 'target-changed');
    }
    await installed();
    return ack.mutationResult;
  }])) as Pick<PptxAsyncEditorAccess, keyof PresentationCommandMutationMethods>;
  const access: PptxAsyncEditorAccess = Object.freeze({
    ...mutations,
    encodeStateVector: () => read('encodeStateVector'),
    encodeStateAsUpdate: (vector) => read('encodeStateAsUpdate', vector),
    proposalSlideStrip: (id) => read('proposalSlideStrip', id),
    layoutProposalDiffSlideById: (id, slideId) => read('layoutProposalDiffSlideById', id, slideId),
    previewProposal: (id) => read('previewProposal', id), layoutSlide: (index) => read('layoutSlide', index),
    slideMotion: (slideId) => read('slideMotion', slideId),
    chartData: (slideId, shapeId) => read('chartData', slideId, shapeId),
    theme: () => read('theme'),
    builtinThemes: () => read('builtinThemes'),
    themeFromFile: (bytes) => read('themeFromFile', bytes),
    shapeMedia: (slideId, shapeId) => read('shapeMedia', slideId, shapeId),
    mediaFile: (asset) => read('mediaFile', asset),
    findAllText: (query, options) => read('findAllText', query, options),
    commentFlavor: () => read('commentFlavor'),
    layoutProposalSlide: (id, index) => read('layoutProposalSlide', id, index), layoutProposalDiffSlide: (id, index) => read('layoutProposalDiffSlide', id, index),
    comments: () => read('comments'), snapshot: () => read('snapshot'), story: (id) => read('story', id), findText: api.findText,
    searchText: (query, options) => read('searchText', query, options), listProposals: () => read('listProposals'),
    exportStructured: api.exportStructured, exportMarkdown: api.exportMarkdown,
    version: api.version, readContent: api.readContent, validateEdits: api.validateEdits, applyEdits: api.applyEdits,
    registerFont: (face) => register(face, false), registerFallbackFont: (face) => register(face, true),
  });
  return Object.defineProperties(api, {
    handle: { get() { throw new PptxWorkerUnsupportedError('handle', `handleAsync() or ${LEGACY_SYNC_API}={true} for synchronous access`); } },
  });
}
