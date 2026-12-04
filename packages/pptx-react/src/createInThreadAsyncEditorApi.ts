import { PRESENTATION_COMMAND_MUTATIONS } from '@betteroffice/pptx/worker';
import type { PptxFontFace } from '@betteroffice/pptx';
import type { PptxAsyncCollaborationOptions, PptxContentCollaborationOptions, PptxEditorApi } from './PptxEditor';
import { PptxCommandAdmissionError } from './commands/createPptxCommandStore';
import type { PptxAsyncEditorApi, PptxAsyncEditorAccess } from './worker/createPeerlessEditorApi';
import { slideGroupRefusal } from './slideGroups';

/** Without a clientId, each opened handle generates its own. */
export function asyncCollaboration(options?: PptxAsyncCollaborationOptions): PptxContentCollaborationOptions | undefined {
  if (!options) return;
  const { onReplica, ...rest } = options;
  return { ...rest, onReplica: (replica) => onReplica?.(replica ? {
    clientId: replica.clientId,
    encodeStateVector: async () => replica.encodeStateVector(),
    encodeStateAsUpdate: async (vector) => replica.encodeStateAsUpdate(vector),
    applyUpdate: async (update) => replica.applyUpdate(update),
    onUpdate: (listener) => replica.onUpdate(listener),
  } : null) };
}

export function createInThreadAsyncEditorApi(api: PptxEditorApi, readOnly: () => boolean,
  saved?: (bytes: Uint8Array) => void): PptxAsyncEditorApi {
  const handle = api.handle;
  async function read<T>(operation: () => T): Promise<T> {
    await api.flushPendingInput();
    return operation();
  }
  async function mutate<T>(operation: () => T): Promise<T> {
    return read(() => {
      if (readOnly()) throw new PptxCommandAdmissionError('read-only');
      const value = operation();
      api.refresh();
      return value;
    });
  }
  const accessMethods = ['snapshot', 'story', 'searchText', 'listProposals', 'comments', 'previewProposal',
    'layoutSlide', 'layoutProposalSlide', 'layoutProposalDiffSlide', 'layoutProposalDiffSlideById', 'proposalSlideStrip', 'encodeStateVector', 'encodeStateAsUpdate',
    'exportStructured', 'exportMarkdown', 'findAllText', 'commentFlavor', 'chartData', 'theme', 'builtinThemes', 'themeFromFile', 'shapeMedia', 'mediaFile'] as const;
  const operations = Object.fromEntries([...accessMethods, ...PRESENTATION_COMMAND_MUTATIONS].map((method) => [
    method, (...args: unknown[]) => {
      const invoke = () => Reflect.apply(handle[method], handle, args);
      return (PRESENTATION_COMMAND_MUTATIONS as readonly string[]).includes(method) ? mutate(invoke) : read(invoke);
    },
  ]));
  const register = (face: PptxFontFace, fallback: boolean) => mutate(() =>
    fallback ? handle.registerFallbackFont(face) : handle.registerFont(face));
  const access = Object.freeze({ ...operations,
    version: api.version, readContent: api.readContent, findText: api.findText,
    validateEdits: api.validateEdits, applyEdits: api.applyEdits,
    registerFont: (face: PptxFontFace) => register(face, false),
    registerFallbackFont: (face: PptxFontFace) => register(face, true),
  }) as PptxAsyncEditorAccess;
  const navigate = (slide: number) => read(() => api.goToSlide(slide));
  const slideGroup = <T,>(action: 'move' | 'duplicate' | 'delete', slideIds: readonly string[], operation: () => T,
    toIndex?: number, sectionId?: string) => mutate(() => {
    const snapshot = handle.snapshot();
    const code = slideGroupRefusal(snapshot.slides.map((slide) => slide.id), slideIds, action, toIndex,
      { id: sectionId, sections: snapshot.sections ?? [] });
    if (code) throw new PptxCommandAdmissionError(code);
    return operation();
  });
  const workerOnly = (operation: string) => new Error(`${operation} needs the worker presentation editor, which this browser cannot run`);
  const save = () => read(() => { const bytes = api.save(); saved?.(bytes); return bytes; });
  return {
    get view(): never { throw workerOnly('view'); },
    get slideshow(): never { throw workerOnly('slideshow'); },
    paintThumbnail: () => Promise.reject(workerOnly('paintThumbnail')),
    paintLayout: () => Promise.reject(workerOnly('paintLayout')),
    selectSlides: () => { throw workerOnly('selectSlides'); },
    selectAnimation: () => { throw workerOnly('selectAnimation'); },
    slideAnimations: (slideId) => read(() => handle.slideMotion(slideId).animations ?? []),
    selectShapes: () => Promise.reject(workerOnly('selectShapes')),
    selectComment: () => Promise.reject(workerOnly('selectComment')),
    findAll: (query, options) => read(() => handle.findAllText(query, options)),
    selectMatch: () => Promise.reject(workerOnly('selectMatch')),
    moveSlides: (slideIds, toIndex, sectionId) => slideGroup('move', slideIds, () => {
      handle.moveSlides(slideIds, toIndex, sectionId);
    }, toIndex, sectionId),
    duplicateSlides: (slideIds) => slideGroup('duplicate', slideIds,
      () => handle.duplicateSlides(slideIds).map((receipt) => receipt.slideId)),
    deleteSlides: (slideIds) => slideGroup('delete', slideIds, () => { handle.deleteSlides(slideIds); }),
    setSlideNotes: (slideId, text) => mutate(() => handle.setSlideNotes(slideId, text)),
    chartData: (slideId, shapeId) => read(() => handle.chartData(slideId, shapeId)),
    setChartData: (slideId, shapeId, table) => mutate(() => { handle.setChartData(slideId, shapeId, table); }),
    theme: () => read(() => handle.theme()),
    builtinThemes: () => read(() => handle.builtinThemes()),
    themeFromFile: (bytes) => read(() => handle.themeFromFile(bytes)),
    applyTheme: (theme) => mutate(() => {
      if ('builtin' in theme) handle.applyBuiltinTheme(theme.builtin);
      else handle.applyTheme(theme);
    }),
    setThemeColor: (slot, color) => mutate(() => { handle.setThemeColor(slot, color); }),
    insertMedia: () => Promise.reject(workerOnly('insertMedia')),
    setMediaOptions: (slideId, shapeId, options) => mutate(() => { handle.setMediaOptions(slideId, shapeId, options); }),
    mediaFile: (slideId, shapeId) => read(() => {
      const media = handle.shapeMedia(slideId, shapeId);
      if (!media.asset) throw new PptxCommandAdmissionError('media-unavailable');
      return { media, bytes: handle.mediaFile(media.asset) };
    }),
    setThemeFont: (slot, typeface) => mutate(() => { handle.setThemeFont(slot, typeface); }),
    commands: api.commands,
    get hydrated() { return true; },
    failure: undefined,
    whenHydrated: api.flushPendingInput,
    handleAsync: () => read(() => access),
    save,
    saveAsync: save,
    recoverySave: () => read(() => ({ bytes: api.save(), recovery: true as const, throughSeq: 0, version: handle.version() })),
    flushPendingInput: api.flushPendingInput,
    version: api.version,
    readContent: api.readContent,
    findText: api.findText,
    exportStructured: access.exportStructured,
    exportMarkdown: access.exportMarkdown,
    validateEdits: api.validateEdits,
    applyEdits: api.applyEdits,
    getPositionAtPoint: (x, y) => read(() => api.getPositionAtPoint(x, y)),
    clearSelection: () => read(api.clearSelection),
    selectText: (target) => read(() => api.selectText(target)),
    goToSlide: navigate,
    goToSlideAsync: navigate,
    refresh: () => read(api.refresh),
    refreshProposals: () => read(api.refreshProposals),
    focus: api.focus,
  };
}
