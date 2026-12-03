import type { HyperlinkTarget, ParagraphPropertiesPatch, TextStyle } from '@betteroffice/pptx';
import type { PresentationCommandAck } from '@betteroffice/pptx/worker';
import type { PptxTextEnvironment } from '../commands/evaluate';
import type { FormattingAction } from '../components/toolbarTypes';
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
  const formatting = view.editState.toolbar.formatting;
  let patch: TextStyle;
  switch (action) {
    case 'bold': patch = { bold: formatting?.bold !== true }; break;
    case 'italic': patch = { italic: formatting?.italic !== true }; break;
    case 'underline': patch = { underline: formatting?.underline != null && formatting.underline !== 'none' ? 'none' : 'sng' }; break;
    case 'strikethrough': patch = { strike: formatting?.strike === 'sngStrike' || formatting?.strike === 'dblStrike' ? 'noStrike' : 'sngStrike' }; break;
    default:
      switch (action.type) {
        case 'fontFamily': patch = { fontFamily: action.value }; break;
        case 'fontSize': patch = { fontSizePt: action.value }; break;
        case 'textColor': patch = { color: action.value }; break;
        default: return null;
      }
  }
  return store.dispatch({ kind: 'formatText', payload: { ...payload, patch,
    ...(typeof action === 'string' ? { toggle: action } : {}) } });
}
