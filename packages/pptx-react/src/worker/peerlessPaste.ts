import { DEFAULT_EDITOR_TEXT_STYLE, type PresentationCommandAck, type PresentationRichParagraph } from '@betteroffice/pptx/worker';
import { htmlToPaste } from './pasteHtml';
import { peerlessInputReference } from './peerlessViewStore';
import { peerlessImagePreparation } from './usePeerlessInsertion';
import type { PeerlessPresentation } from './usePeerlessPresentation';

/** What a paste carries: image files, and the HTML and plain text of the clipboard. */
export interface PeerlessClipboardData {
  files: readonly File[];
  html: string;
  text: string;
}

/** The largest image a paste takes, as an inserted picture does. */
export const MAX_PASTED_IMAGE_BYTES = 8 * 1024 * 1024;
/** The most HTML a paste reads for its formatting; longer HTML pastes as its plain text. */
export const MAX_PASTED_HTML_CHARS = 4 * 1024 * 1024;
/** The most paragraphs, runs in one paragraph and runs in all a formatted paste inserts. */
export const MAX_PASTED_PARAGRAPHS = 10_000;
export const MAX_PASTED_PARAGRAPH_RUNS = 10_000;
export const MAX_PASTED_RUNS = 50_000;

/** A paste the editor refuses, with the key of the message a host shows. */
export class PeerlessPasteError extends Error {
  constructor(readonly key: 'paste.imageTooLarge' | 'paste.imageUnsupported' | 'paste.textTooLong', message: string) {
    super(message);
    this.name = 'PeerlessPasteError';
  }
}

/** What a paste inserts: a picture, or text with the paragraphs its HTML formats. */
export type PeerlessPasteContent =
  | { kind: 'picture'; file: File }
  | { kind: 'text'; text: string; rich: PresentationRichParagraph[] | null };

/**
 * @internal The clipboard's text, formatted when it has HTML, and its image only when it holds
 * no text, as PowerPoint pastes what Word, Excel and web pages copy; `null` with nothing to
 * paste. HTML over {@link MAX_PASTED_HTML_CHARS} pastes as its plain text, or is refused without one.
 */
export function pasteContent(data: PeerlessClipboardData, translate: (key: PeerlessPasteError['key']) => string,
  plain = false): PeerlessPasteContent | null {
  const html = plain ? '' : data.html;
  const readable = html.length <= MAX_PASTED_HTML_CHARS;
  const rich = html && readable ? htmlToPaste(html) : null;
  const text = rich?.text ?? data.text.replace(/\r\n?/gu, '\n');
  const image = plain ? undefined : data.files.find((file) => file.type.startsWith('image/'));
  if (!text.trim()) {
    if (image) return { kind: 'picture', file: image };
    if (!readable) throw new PeerlessPasteError('paste.textTooLong', translate('paste.textTooLong'));
    if (!text) return null;
  }
  return { kind: 'text', text, rich: rich?.paragraphs ?? null };
}

/** @internal Refuses paragraphs past the paste limits, which the worker would refuse. */
export function checkPastedParagraphs(paragraphs: readonly PresentationRichParagraph[],
  translate: (key: PeerlessPasteError['key']) => string): void {
  let runs = 0;
  for (const paragraph of paragraphs) {
    runs += paragraph.runs.length;
    if (paragraph.runs.length > MAX_PASTED_PARAGRAPH_RUNS) break;
  }
  if (paragraphs.length > MAX_PASTED_PARAGRAPHS || runs > MAX_PASTED_RUNS ||
    paragraphs.some((paragraph) => paragraph.runs.length > MAX_PASTED_PARAGRAPH_RUNS)) {
    throw new PeerlessPasteError('paste.textTooLong', translate('paste.textTooLong'));
  }
}

let nextPasteGroup = 0;

/** @internal A rect, in EMU, that fits `width` by `height` pixels inside the slide, centred, never enlarged. */
export function fittedRect(width: number, height: number, frame: { width: number; height: number },
  size: { width: number; height: number }): { x: number; y: number; width: number; height: number } {
  const scale = Math.min(frame.width / width, frame.height / height, 1);
  const emuWidth = width * scale * size.width / frame.width;
  const emuHeight = height * scale * size.height / frame.height;
  return { x: Math.round((size.width - emuWidth) / 2), y: Math.round((size.height - emuHeight) / 2),
    width: Math.max(1, Math.round(emuWidth)), height: Math.max(1, Math.round(emuHeight)) };
}

const IMAGE_TYPES = ['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp'];

async function pastePicture(run: PeerlessPresentation, file: File, translate: (key: PeerlessPasteError['key']) => string):
  Promise<PresentationCommandAck | null> {
  const type = file.type === 'image/jpg' ? 'image/jpeg' : file.type;
  if (!IMAGE_TYPES.includes(type)) throw new PeerlessPasteError('paste.imageUnsupported', translate('paste.imageUnsupported'));
  if (file.size === 0 || file.size > MAX_PASTED_IMAGE_BYTES) {
    throw new PeerlessPasteError('paste.imageTooLarge', translate('paste.imageTooLarge'));
  }
  const slideId = run.store.getSnapshot().confirmed?.frame.slideId;
  if (!slideId) return null;
  const prepared = await peerlessImagePreparation.prepare(file, run);
  run.require();
  const confirmed = run.store.getSnapshot().confirmed;
  if (confirmed?.frame.slideId !== slideId) return null;
  const rect = fittedRect(prepared.width, prepared.height, confirmed.displayList, run.client.state.size);
  return run.store.dispatch({ kind: 'insertPicture', payload: { ...prepared, slideId, name: file.name || 'Picture', rect,
    inputTime: performance.now(), undoGroup: `paste-${++nextPasteGroup}` } });
}

/** @internal Plain text as paragraphs of one run each. */
export function plainParagraphs(text: string): PresentationRichParagraph[] {
  return text.replace(/\r\n?/gu, '\n').split('\n').map((line) => ({ runs: line ? [{ text: line }] : [] }));
}

/**
 * @internal Pastes text, formatted when the clipboard has HTML, at the caret or as a new text box,
 * or an image the clipboard holds without text as a picture fitted to the slide; `null` when there
 * is nothing to paste or the slide changed. Images over {@link MAX_PASTED_IMAGE_BYTES}, formats a
 * picture cannot hold and text past the paste limits reject with a {@link PeerlessPasteError}.
 */
export async function pastePeerlessClipboard(run: PeerlessPresentation, data: PeerlessClipboardData,
  translate: (key: PeerlessPasteError['key']) => string, plain = false): Promise<PresentationCommandAck | null> {
  run.require();
  const view = run.store.getSnapshot();
  if (view.editState.readOnly || view.composition) return null;
  const content = pasteContent(data, translate, plain);
  if (!content) return null;
  if (content.kind === 'picture') return pastePicture(run, content.file, translate);
  const { text, rich } = content;
  const group = `paste-${++nextPasteGroup}`;
  const selection = view.selection;
  const at = peerlessInputReference(run.store, true);
  if (selection && selection.kind !== 'object' && at) {
    if (rich) checkPastedParagraphs(rich, translate);
    return run.store.dispatch({ kind: 'replaceText', payload: { at, text, ...(rich ? { paragraphs: rich } : {}),
      inputTime: performance.now(), undoGroup: group } });
  }
  const confirmed = view.confirmed;
  if (!confirmed) return null;
  const size = run.client.state.size;
  const paragraphs = rich ?? plainParagraphs(text);
  checkPastedParagraphs(paragraphs, translate);
  const lines = paragraphs.length;
  const width = Math.round(size.width * 0.8);
  const height = Math.min(Math.round(size.height * 0.8), Math.max(1, lines) * 457_200);
  return run.store.dispatch({ kind: 'insertTextBox', payload: { slideId: confirmed.frame.slideId,
    draft: { name: 'TextBox', rect: { x: Math.round((size.width - width) / 2), y: Math.round((size.height - height) / 2),
      width, height }, text: '', style: DEFAULT_EDITOR_TEXT_STYLE },
    paragraphs, inputTime: performance.now(), undoGroup: group } });
}

/** @internal The clipboard's plain text, read at once so the read keeps the user's gesture. */
export function readPlainClipboard(): Promise<string> {
  if (typeof navigator === 'undefined' || typeof navigator.clipboard?.readText !== 'function') {
    return Promise.reject(new DOMException('Clipboard unavailable', 'NotAllowedError'));
  }
  return navigator.clipboard.readText();
}

/** @internal What the async clipboard holds, read once. */
export async function readClipboard(): Promise<PeerlessClipboardData> {
  if (typeof navigator === 'undefined' || !navigator.clipboard) throw new DOMException('Clipboard unavailable', 'NotAllowedError');
  if (typeof navigator.clipboard.read !== 'function') return { files: [], html: '', text: await readPlainClipboard() };
  const items = await navigator.clipboard.read();
  const files: File[] = [];
  let html = '';
  let text = '';
  for (const item of items) {
    for (const type of item.types) {
      if (type.startsWith('image/') && !files.length) {
        const blob = await item.getType(type);
        files.push(new File([blob], 'Picture', { type }));
      } else if (type === 'text/html' && !html) html = await (await item.getType(type)).text();
      else if (type === 'text/plain' && !text) text = await (await item.getType(type)).text();
    }
  }
  return { files, html, text };
}
