import type { HyperlinkTarget, ParagraphPropertiesPatch, TextStyle } from '@betteroffice/pptx';
import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { PptxTextEnvironment } from '../commands/evaluate';
import type { FormattingAction } from '../components/toolbarTypes';
import { nextFontSize } from '../commands/evaluate';
import { peerlessInputReference, type PeerlessViewSnapshot, type PeerlessViewStore } from './peerlessViewStore';

export function peerlessTextContext(view: PeerlessViewSnapshot): PptxTextEnvironment | null {
  if (!view.selection || !view.editState.toolbar.target) return null;
  const { formatting, alignment, paragraph, link } = view.editState.toolbar;
  const kind = view.selection.kind === 'shape' || view.selection.kind === 'object' ? 'shape'
    : view.selection.anchor === view.selection.focus ? 'caret' : 'range';
  const highlight = formatting?.highlight;
  return {
    kind,
    bold: formatting?.bold ?? 'mixed', italic: formatting?.italic ?? 'mixed',
    underline: formatting?.underline == null ? 'mixed' : formatting.underline !== 'none',
    strikethrough: formatting == null || formatting.strike === null ? 'mixed' : formatting.strike === 'sngStrike' || formatting.strike === 'dblStrike',
    fontFamily: formatting?.fontFamily ?? null, fontSize: formatting?.fontSizePt ?? null,
    color: formatting?.color ?? null, alignment,
    list: paragraph ? paragraph.list : undefined, levels: paragraph?.levels ?? null,
    lineSpacing: paragraph ? paragraph.lineSpacing : undefined,
    spaceBefore: paragraph ? paragraph.spaceBefore : undefined, spaceAfter: paragraph ? paragraph.spaceAfter : undefined,
    highlight: highlight === undefined || highlight === null && kind === 'caret' ? 'none' : highlight,
    link: link ?? null,
  };
}

function textInput(store: PeerlessViewStore) {
  const view = store.getSnapshot();
  const at = peerlessInputReference(store, true);
  if (!at || view.editState.readOnly || view.composition) return null;
  return { at, inputTime: performance.now(), undoGroup: 'format' };
}

/** Sets list, level or spacing properties on the selected paragraphs. */
export function peerlessParagraphCommand(store: PeerlessViewStore,
  properties: ParagraphPropertiesPatch): Promise<PresentationCommandAck> | null {
  const payload = textInput(store);
  return payload && store.dispatch({ kind: 'setParagraphProperties', payload: { ...payload, properties } });
}

/** Links the selected text, or at a caret the link around it; `null` removes the link. */
export function peerlessLinkCommand(store: PeerlessViewStore,
  link: HyperlinkTarget | null): Promise<PresentationCommandAck> | null {
  const payload = textInput(store);
  return payload && store.dispatch({ kind: 'setTextLink', payload: { ...payload, link } });
}

/** Highlights the selected text; at a caret, the text typed next. */
export function peerlessHighlightCommand(store: PeerlessViewStore,
  color: string | null): Promise<PresentationCommandAck> | null {
  const payload = textInput(store);
  return payload && store.dispatch({ kind: 'formatText', payload: { ...payload, patch: { highlight: color } } });
}

type FormatAction = FormattingAction | { type: 'fontSizeStep'; direction: 'increase' | 'decrease'; sizes: readonly number[] };

/** The style a run-formatting action sets, toggles read from `formatting`; `null` for alignment. */
export function formattingPatch(formatting: PeerlessViewSnapshot['editState']['toolbar']['formatting'],
  action: FormatAction, fallbackPoints: number): TextStyle | null {
  switch (action) {
    case 'bold': return { bold: formatting?.bold !== true };
    case 'italic': return { italic: formatting?.italic !== true };
    case 'underline': return { underline: formatting?.underline != null && formatting.underline !== 'none' ? 'none' : 'sng' };
    case 'strikethrough': return { strike: formatting?.strike === 'sngStrike' || formatting?.strike === 'dblStrike' ? 'noStrike' : 'sngStrike' };
  }
  switch (action.type) {
    case 'fontFamily': return { fontFamily: action.value };
    case 'fontSize': return { fontSizePt: action.value };
    case 'textColor': return { color: action.value };
    case 'fontSizeStep':
      return { fontSizePt: nextFontSize(formatting?.fontSizePt ?? fallbackPoints, action.sizes, action.direction === 'increase' ? 1 : -1) };
    default: return null;
  }
}

export function formatPeerlessText(store: PeerlessViewStore, action: FormattingAction |
  { type: 'fontSizeStep'; direction: 'increase' | 'decrease'; sizes: readonly number[] },
  inputTime = performance.now()): Promise<PresentationCommandAck> | null {
  const view = store.getSnapshot();
  const at = peerlessInputReference(store, true);
  if (!at || view.editState.readOnly || view.composition) return null;
  const payload = { at, inputTime, undoGroup: 'format' };
  if (typeof action !== 'string' && action.type === 'fontSizeStep') {
    return store.dispatch({ kind: 'formatText', payload: { ...payload, patch: {},
      fontSizeStep: { direction: action.direction, sizes: [...action.sizes] } } });
  }
  if (typeof action !== 'string' && action.type === 'align') {
    return store.dispatch({ kind: 'setParagraphAlignment', payload: { ...payload, alignment: action.value } });
  }
  const patch = formattingPatch(view.editState.toolbar.formatting, action, 18);
  if (!patch) return null;
  return store.dispatch({ kind: 'formatText', payload: { ...payload, patch,
    ...(typeof action === 'string' ? { toggle: action } : {}) } });
}
