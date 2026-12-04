import type {
  PptxCommandArgs,
  PptxCommandDescriptor,
  PptxCommandId,
  PptxCommandShortcut,
  PptxPluginCommandId,
} from './types';
import {
  normalizeChord as normalizeHostChord,
  parseChord,
} from '../../../../shared/keyboard/format';

export { formatChord, isMacPlatform } from '../../../../shared/keyboard/format';

/** `chord` in canonical form, or null; contributed chords name `Mod`, never a physical `Ctrl`. */
export function normalizeChord(chord: string): string | null {
  const canonical = normalizeHostChord(chord);
  return canonical && !parseChord(canonical).ctrl ? canonical : null;
}

type DescriptorTable = { readonly [K in PptxCommandId]: PptxCommandDescriptor<K> };

function descriptor<K extends PptxCommandId>(
  id: K,
  labelKey: PptxCommandDescriptor<K>['labelKey'],
  mutatesDocument: boolean,
  shortcuts: readonly PptxCommandShortcut<K>[] = []
): PptxCommandDescriptor<K> {
  return Object.freeze({ id, labelKey, mutatesDocument, shortcuts: Object.freeze(shortcuts) });
}

const plain = <K extends PptxCommandId>(chord: string) =>
  ({ chord, args: null } as PptxCommandShortcut<K>);

/** Every PPTX command, with its label and keyboard bindings. */
export const PPTX_COMMAND_DESCRIPTORS: DescriptorTable = Object.freeze({
  cut: descriptor('cut', 'commands.cut', true, [plain('Mod+X')]),
  copy: descriptor('copy', 'commands.copy', false, [plain('Mod+C')]),
  paste: descriptor('paste', 'commands.paste', true, [plain('Mod+V')]),
  pasteAsPlainText: descriptor('pasteAsPlainText', 'commands.pastePlainText', true, [
    plain('Mod+Shift+V'),
  ]),
  deleteObject: descriptor('deleteObject', 'commands.delete', true),
  deleteSlide: descriptor('deleteSlide', 'toolbar.deleteSlide', true),
  duplicateSlide: descriptor('duplicateSlide', 'commands.duplicateSlide', true),
  tableInsert: descriptor('tableInsert', 'commands.insert', true),
  tableDelete: descriptor('tableDelete', 'commands.delete', true),
  insertTable: descriptor('insertTable', 'toolbar.insertTable', true),
  tableCellFill: descriptor('tableCellFill', 'toolbar.cellFill', true),
  tableBorders: descriptor('tableBorders', 'toolbar.cellBorders', true),
  mergeCells: descriptor('mergeCells', 'toolbar.mergeCells', true),
  splitCell: descriptor('splitCell', 'toolbar.splitCell', true),
  tableDistribute: descriptor('tableDistribute', 'toolbar.distributeTable', true),
  tableStyleOptions: descriptor('tableStyleOptions', 'toolbar.tableStyleOptions', true),
  cropPicture: descriptor('cropPicture', 'toolbar.cropPicture', true),
  replaceImage: descriptor('replaceImage', 'toolbar.replaceImage', true),
  resetPicture: descriptor('resetPicture', 'toolbar.resetPicture', true),
  altText: descriptor('altText', 'toolbar.altText', true),
  chartData: descriptor('chartData', 'toolbar.chartData', true),
  insertMedia: descriptor('insertMedia', 'toolbar.insertMedia', true),
  mediaOptions: descriptor('mediaOptions', 'toolbar.mediaOptions', true),
  theme: descriptor('theme', 'toolbar.theme', true),
  themeColor: descriptor('themeColor', 'toolbar.themeColor', true),
  themeFont: descriptor('themeFont', 'toolbar.themeFont', true),
  slideLayout: descriptor('slideLayout', 'toolbar.slideLayout', true),
  slideBackground: descriptor('slideBackground', 'toolbar.slideBackground', true),
  hideSlide: descriptor('hideSlide', 'toolbar.hideSlide', true),
  addSection: descriptor('addSection', 'toolbar.addSection', true),
  renameSection: descriptor('renameSection', 'toolbar.renameSection', true),
  removeSection: descriptor('removeSection', 'toolbar.removeSection', true),
  moveSection: descriptor('moveSection', 'toolbar.moveSection', true),
  slideSize: descriptor('slideSize', 'toolbar.slideSize', true),
  editMaster: descriptor('editMaster', 'toolbar.editMaster', false),
  slideTransition: descriptor('slideTransition', 'toolbar.slideTransition', true),
  addAnimation: descriptor('addAnimation', 'toolbar.addAnimation', true),
  animation: descriptor('animation', 'toolbar.animation', true),
  removeAnimation: descriptor('removeAnimation', 'toolbar.removeAnimation', true),
  moveAnimation: descriptor('moveAnimation', 'toolbar.moveAnimation', true),
  bold: descriptor('bold', 'toolbar.bold', true, [plain('Mod+B')]),
  italic: descriptor('italic', 'toolbar.italic', true, [plain('Mod+I')]),
  underline: descriptor('underline', 'toolbar.underline', true, [plain('Mod+U')]),
  strikethrough: descriptor('strikethrough', 'toolbar.strikethrough', true),
  fontFamily: descriptor('fontFamily', 'toolbar.fontFamily', true),
  fontSize: descriptor('fontSize', 'toolbar.fontSize', true),
  fontSizeStep: descriptor('fontSizeStep', 'commands.fontSizeStep', true),
  textColor: descriptor('textColor', 'toolbar.textColor', true),
  alignment: descriptor('alignment', 'toolbar.groups.alignment', true),
  bulletList: descriptor('bulletList', 'toolbar.bulletList', true),
  numberedList: descriptor('numberedList', 'toolbar.numberedList', true),
  listLevel: descriptor('listLevel', 'toolbar.listLevel', true),
  lineSpacing: descriptor('lineSpacing', 'toolbar.lineSpacing', true),
  spaceBefore: descriptor('spaceBefore', 'toolbar.spaceBefore', true),
  spaceAfter: descriptor('spaceAfter', 'toolbar.spaceAfter', true),
  highlight: descriptor('highlight', 'toolbar.highlight', true),
  link: descriptor('link', 'toolbar.link', true),
  insertSlide: descriptor('insertSlide', 'toolbar.newSlide', true),
  insertImage: descriptor('insertImage', 'toolbar.insertImage', true),
  tool: descriptor('tool', 'toolbar.groups.tools', false),
  shapeFill: descriptor('shapeFill', 'toolbar.fillColor', true),
  shapeStrokeColor: descriptor('shapeStrokeColor', 'toolbar.borderColor', true),
  shapeStrokeWidth: descriptor('shapeStrokeWidth', 'toolbar.borderWidth', true),
  shapeAdjustment: descriptor('shapeAdjustment', 'toolbar.shapeAdjustment', true),
  zOrder: descriptor('zOrder', 'toolbar.arrange', true),
  rotate: descriptor('rotate', 'toolbar.rotate', true),
  flip: descriptor('flip', 'toolbar.flip', true),
  align: descriptor('align', 'toolbar.alignObjects', true),
  group: descriptor('group', 'toolbar.group', true, [plain('Mod+G')]),
  ungroup: descriptor('ungroup', 'toolbar.ungroup', true, [plain('Mod+Shift+G')]),
  shapeGeometry: descriptor('shapeGeometry', 'toolbar.shapeGeometry', true),
  duplicate: descriptor('duplicate', 'toolbar.duplicate', true, [plain('Mod+D')]),
  shapeStrokeDash: descriptor('shapeStrokeDash', 'toolbar.lineDash', true),
  shapeArrows: descriptor('shapeArrows', 'toolbar.arrows', true),
  save: descriptor('save', 'toolbar.save', false, [plain('Mod+S')]),
  exportPng: descriptor('exportPng', 'toolbar.exportPng', false),
  slideshow: descriptor('slideshow', 'toolbar.present', false),
  undo: descriptor('undo', 'toolbar.undo', true, [plain('Mod+Z')]),
  redo: descriptor('redo', 'toolbar.redo', true, [plain('Mod+Shift+Z'), plain('Mod+Y')]),
  zoom: descriptor('zoom', 'toolbar.groups.zoom', false),
  proposalsPanel: descriptor('proposalsPanel', 'proposals.title', false),
  proposalSelect: descriptor('proposalSelect', 'proposals.canvasTitle', false),
  proposalDiff: descriptor('proposalDiff', 'proposals.showDiff', false),
  proposalAccept: descriptor('proposalAccept', 'proposals.accept', true),
  proposalReject: descriptor('proposalReject', 'proposals.reject', true),
  addComment: descriptor('addComment', 'toolbar.addComment', true),
  replyComment: descriptor('replyComment', 'toolbar.replyComment', true),
  editComment: descriptor('editComment', 'toolbar.editComment', true),
  resolveComment: descriptor('resolveComment', 'toolbar.resolveComment', true),
  deleteComment: descriptor('deleteComment', 'toolbar.deleteComment', true),
  replaceText: descriptor('replaceText', 'toolbar.replaceText', true),
  replaceAll: descriptor('replaceAll', 'toolbar.replaceAll', true),
});

export const PPTX_COMMAND_IDS = Object.freeze(
  Object.keys(PPTX_COMMAND_DESCRIPTORS) as PptxCommandId[]
);

export function isPptxCommandId(value: unknown): value is PptxCommandId {
  return (
    typeof value === 'string' &&
    Object.prototype.hasOwnProperty.call(PPTX_COMMAND_DESCRIPTORS, value)
  );
}

const PLUGIN_COMMAND_ID =
  /^plugin:[A-Za-z0-9](?:[A-Za-z0-9._-]*[A-Za-z0-9])?\/[A-Za-z0-9](?:[A-Za-z0-9._-]*[A-Za-z0-9])?$/;

export function isPluginCommandId(value: unknown): value is PptxPluginCommandId {
  return typeof value === 'string' && PLUGIN_COMMAND_ID.test(value);
}

/** Arguments a control uses when none are bound. */
export function defaultArgs<K extends PptxCommandId>(id: K): PptxCommandArgs[K] {
  return (id === 'insertSlide' ? {} : null) as PptxCommandArgs[K];
}
