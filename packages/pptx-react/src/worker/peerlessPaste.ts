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

/** A paste the editor refuses, with the key of the message a host shows. */
export class PeerlessPasteError extends Error {
  constructor(readonly key: 'paste.imageTooLarge' | 'paste.imageUnsupported', message: string) {
    super(message);
    this.name = 'PeerlessPasteError';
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
 * @internal Pastes an image as a picture fitted to the slide, or text, formatted when the clipboard
 * has HTML, at the caret or as a new text box; `null` when there is nothing to paste or the slide
 * changed. Images over {@link MAX_PASTED_IMAGE_BYTES} and formats a picture cannot hold reject with
 * a {@link PeerlessPasteError}.
 */
export async function pastePeerlessClipboard(run: PeerlessPresentation, data: PeerlessClipboardData,
  translate: (key: PeerlessPasteError['key']) => string, plain = false): Promise<PresentationCommandAck | null> {
  run.require();
  const view = run.store.getSnapshot();
  if (view.editState.readOnly || view.composition) return null;
  const image = plain ? undefined : data.files.find((file) => file.type.startsWith('image/'));
  if (image) return pastePicture(run, image, translate);
  const rich = !plain && data.html ? htmlToPaste(data.html) : null;
  const text = rich?.text ?? data.text.replace(/\r\n?/gu, '\n');
  if (!text) return null;
  const group = `paste-${++nextPasteGroup}`;
  const selection = view.selection;
  const at = peerlessInputReference(run.store, true);
  if (selection && selection.kind !== 'object' && at) {
    return run.store.dispatch({ kind: 'replaceText', payload: { at, text, ...(rich ? { paragraphs: rich.paragraphs } : {}),
      inputTime: performance.now(), undoGroup: group } });
  }
  const confirmed = view.confirmed;
  if (!confirmed) return null;
  const size = run.client.state.size;
  const lines = (rich?.paragraphs.length ?? text.split('\n').length);
  const width = Math.round(size.width * 0.8);
  const height = Math.min(Math.round(size.height * 0.8), Math.max(1, lines) * 457_200);
  return run.store.dispatch({ kind: 'insertTextBox', payload: { slideId: confirmed.frame.slideId,
    draft: { name: 'TextBox', rect: { x: Math.round((size.width - width) / 2), y: Math.round((size.height - height) / 2),
      width, height }, text: '', style: DEFAULT_EDITOR_TEXT_STYLE },
    paragraphs: rich?.paragraphs ?? plainParagraphs(text), inputTime: performance.now(), undoGroup: group } });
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
