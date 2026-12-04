import type { TextStyle } from '@betteroffice/pptx';
import type { PresentationRichParagraph, PresentationRichRun } from '@betteroffice/pptx/worker';

/** Formatted text from the clipboard: its plain text and the paragraphs the worker inserts. */
export interface PastedText {
  text: string;
  paragraphs: PresentationRichParagraph[];
}

interface Format {
  style: TextStyle;
  link?: string;
  pre: boolean;
}

const BLOCKS = new Set(['address', 'article', 'aside', 'blockquote', 'dd', 'div', 'dl', 'dt', 'figcaption', 'figure',
  'footer', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'header', 'hr', 'li', 'main', 'nav', 'ol', 'p', 'pre', 'section',
  'table', 'tbody', 'thead', 'tfoot', 'tr', 'ul']);
const SKIPPED = new Set(['head', 'script', 'style', 'template', 'noscript', 'title', 'meta', 'link', 'object', 'iframe',
  'svg', 'math', 'img', 'video', 'audio', 'canvas', 'input', 'button', 'select', 'textarea']);
const HEADING_POINTS: Record<string, number> = { h1: 24, h2: 20, h3: 16, h4: 14, h5: 12, h6: 11 };
const NAMED_COLORS: Record<string, string> = { black: '#000000', white: '#ffffff', red: '#ff0000', green: '#008000',
  blue: '#0000ff', yellow: '#ffff00', gray: '#808080', grey: '#808080', orange: '#ffa500', purple: '#800080',
  navy: '#000080', teal: '#008080', maroon: '#800000', silver: '#c0c0c0', lime: '#00ff00', aqua: '#00ffff',
  cyan: '#00ffff', fuchsia: '#ff00ff', magenta: '#ff00ff', olive: '#808000', brown: '#a52a2a' };
const LEGACY_FONT_POINTS = [7.5, 10, 12, 13.5, 18, 24, 36];
const LINK = /^(https?:\/\/|mailto:|tel:)/iu;
const ILLEGAL = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff\ud800-\udfff]/gu;

/** `#rrggbb` for a CSS color the editor can keep, or `undefined`. */
export function cssColor(value: string): string | undefined {
  const color = value.trim().toLowerCase();
  if (NAMED_COLORS[color]) return NAMED_COLORS[color];
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/u.exec(color);
  if (hex) {
    const digits = hex[1]!.length === 3 ? [...hex[1]!].map((digit) => digit + digit).join('') : hex[1]!;
    return `#${digits}`;
  }
  const rgb = /^rgba?\(\s*(\d{1,3})[\s,]+(\d{1,3})[\s,]+(\d{1,3})\s*(?:[,/]\s*([\d.]+%?)\s*)?\)$/u.exec(color);
  if (!rgb) return undefined;
  if (rgb[4] !== undefined && parseFloat(rgb[4]) === 0) return undefined;
  const channels = rgb.slice(1, 4).map((channel) => Math.min(255, Number(channel)));
  return `#${channels.map((channel) => channel.toString(16).padStart(2, '0')).join('')}`;
}

/** Points for a CSS font size in `pt`, `px` or `em` of `base`, within the editor's 1 to 400. */
export function cssPoints(value: string, base: number | undefined): number | undefined {
  const size = /^([\d.]+)\s*(pt|px|em|rem|%)?$/u.exec(value.trim().toLowerCase());
  if (!size) return undefined;
  const amount = parseFloat(size[1]!);
  if (!Number.isFinite(amount) || amount <= 0) return undefined;
  const unit = size[2] ?? 'px';
  const points = unit === 'pt' ? amount : unit === 'px' ? amount * 0.75
    : unit === '%' ? (base ?? 12) * amount / 100 : (base ?? 12) * amount;
  return Math.min(400, Math.max(1, Math.round(points * 2) / 2));
}

function fontFamily(value: string): string | undefined {
  const first = value.split(',')[0]?.trim().replace(/^["']|["']$/gu, '').trim();
  if (!first || /^(serif|sans-serif|monospace|cursive|fantasy|system-ui|inherit|initial)$/iu.test(first)) return undefined;
  return first.length <= 256 ? first : undefined;
}

function styled(element: Element, format: Format): Format {
  const tag = element.tagName.toLowerCase();
  const style: TextStyle = { ...format.style };
  let link = format.link;
  if (tag === 'b' || tag === 'strong' || /^h[1-6]$/u.test(tag) || tag === 'th') style.bold = true;
  if (tag === 'i' || tag === 'em' || tag === 'cite' || tag === 'var') style.italic = true;
  if (tag === 'u' || tag === 'ins') style.underline = 'sng';
  if (tag === 's' || tag === 'strike' || tag === 'del') style.strike = 'sngStrike';
  if (HEADING_POINTS[tag]) style.fontSizePt = HEADING_POINTS[tag];
  if (tag === 'code' || tag === 'pre' || tag === 'kbd' || tag === 'samp') style.fontFamily = 'Courier New';
  if (tag === 'a') {
    const href = element.getAttribute('href')?.trim();
    link = href && LINK.test(href) && href.length <= 2048 ? href : undefined;
  }
  if (tag === 'font') {
    const color = element.getAttribute('color');
    if (color && cssColor(color)) style.color = cssColor(color);
    const face = element.getAttribute('face');
    if (face && fontFamily(face)) style.fontFamily = fontFamily(face);
    const size = Number(element.getAttribute('size'));
    if (Number.isInteger(size) && size >= 1 && size <= 7) style.fontSizePt = LEGACY_FONT_POINTS[size - 1];
  }
  const css = (element as HTMLElement).style;
  if (css) {
    const weight = css.fontWeight;
    if (weight === 'bold' || weight === 'bolder' || Number(weight) >= 600) style.bold = true;
    else if (weight === 'normal' || weight === 'lighter' || weight && Number(weight) < 600) style.bold = false;
    if (css.fontStyle === 'italic' || css.fontStyle === 'oblique') style.italic = true;
    else if (css.fontStyle === 'normal') style.italic = false;
    const decoration = `${css.textDecorationLine ?? ''} ${css.textDecoration ?? ''}`;
    if (/underline/u.test(decoration)) style.underline = 'sng';
    if (/line-through/u.test(decoration)) style.strike = 'sngStrike';
    if (css.color && cssColor(css.color)) style.color = cssColor(css.color);
    if (css.fontSize && cssPoints(css.fontSize, style.fontSizePt)) style.fontSizePt = cssPoints(css.fontSize, style.fontSizePt);
    if (css.fontFamily && fontFamily(css.fontFamily)) style.fontFamily = fontFamily(css.fontFamily);
  }
  return { style, link, pre: format.pre || tag === 'pre' };
}

function same(left: PresentationRichRun, right: PresentationRichRun): boolean {
  return left.link === right.link && JSON.stringify(left.style ?? {}) === JSON.stringify(right.style ?? {});
}

/**
 * The paragraphs, runs and lists of clipboard HTML, keeping bold, italic, underline, strike,
 * color, size, font and `http`, `https`, `mailto` and `tel` links; `null` when it holds no text.
 */
export function htmlToPaste(html: string): PastedText | null {
  if (typeof DOMParser === 'undefined') return null;
  const document = new DOMParser().parseFromString(html, 'text/html');
  type Paragraph = { runs: PresentationRichRun[]; list?: 'bullet' | 'number'; level?: number; pre: boolean };
  const paragraphs: Paragraph[] = [];
  let current: Paragraph | null = null;
  const lists: ('bullet' | 'number')[] = [];
  let item: { list: 'bullet' | 'number'; level: number } | null = null;
  const open = (pre: boolean): Paragraph => {
    const paragraph: Paragraph = { runs: [], pre, ...(item ? { list: item.list } : {}),
      ...(item?.level ? { level: item.level } : {}) };
    paragraphs.push(paragraph);
    current = paragraph;
    return paragraph;
  };
  const lineBreak = (pre: boolean) => {
    if (current === null) open(pre);
    current = null;
  };
  const text = (value: string, format: Format) => {
    const cleaned = value.replace(/\r\n?/gu, '\n').replace(ILLEGAL, '');
    const parts = format.pre ? cleaned.split('\n') : [cleaned.replace(/[\s\u00a0]+/gu, (space) => space.includes('\u00a0')
      ? space.replace(/[^\u00a0]/gu, '').replace(/\u00a0/gu, ' ') : ' ')];
    parts.forEach((part, index) => {
      if (index > 0) lineBreak(true);
      if (!part || !format.pre && part === ' ' && current === null) return;
      const paragraph = current ?? open(format.pre);
      const run: PresentationRichRun = { text: part, ...(Object.keys(format.style).length ? { style: { ...format.style } } : {}),
        ...(format.link ? { link: format.link } : {}) };
      const last = paragraph.runs[paragraph.runs.length - 1];
      if (last && same(last, run)) last.text += part;
      else paragraph.runs.push(run);
    });
  };
  const walk = (node: Node, format: Format) => {
    if (node.nodeType === 3) { text(node.textContent ?? '', format); return; }
    if (node.nodeType !== 1) return;
    const element = node as Element;
    const tag = element.tagName.toLowerCase();
    if (SKIPPED.has(tag)) return;
    if (tag === 'br') { lineBreak(format.pre); return; }
    const inner = styled(element, format);
    const block = BLOCKS.has(tag);
    if (block) current = null;
    const outer = item;
    if (tag === 'ul' || tag === 'ol') lists.push(tag === 'ul' ? 'bullet' : 'number');
    if (tag === 'li' && lists.length) item = { list: lists[lists.length - 1]!, level: Math.min(8, lists.length - 1) };
    const cells = tag === 'tr' ? [...element.children].filter((child) => /^t[dh]$/iu.test(child.tagName)) : [];
    if (cells.length) {
      cells.forEach((cell, index) => {
        if (index > 0) text('\t', { ...inner, pre: true });
        for (const child of cell.childNodes) walk(child, styled(cell, inner));
      });
    } else {
      for (const child of element.childNodes) walk(child, inner);
    }
    if (tag === 'ul' || tag === 'ol') lists.pop();
    item = outer;
    if (block) current = null;
  };
  for (const child of document.body?.childNodes ?? []) walk(child, { style: {}, pre: false });
  const collapsed = paragraphs.map((paragraph) => {
    const runs = paragraph.runs.map((run) => ({ ...run }));
    if (!paragraph.pre && runs.length) {
      runs[0]!.text = runs[0]!.text.replace(/^ +/u, '');
      runs[runs.length - 1]!.text = runs[runs.length - 1]!.text.replace(/ +$/u, '');
    }
    return { runs: runs.filter((run) => run.text.length > 0), ...(paragraph.list ? { list: paragraph.list } : {}),
      ...(paragraph.level ? { level: paragraph.level } : {}) };
  });
  while (collapsed.length && collapsed[0]!.runs.length === 0) collapsed.shift();
  while (collapsed.length && collapsed[collapsed.length - 1]!.runs.length === 0) collapsed.pop();
  if (!collapsed.some((paragraph) => paragraph.runs.length)) return null;
  return {
    text: collapsed.map((paragraph) => paragraph.runs.map((run) => run.text).join('')).join('\n'),
    paragraphs: collapsed,
  };
}
