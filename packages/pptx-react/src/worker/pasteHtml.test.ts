import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, test } from 'bun:test';
import { cssColor, cssPoints, htmlToPaste } from './pasteHtml';
import { MAX_PASTED_HTML_CHARS, PeerlessPasteError, checkPastedParagraphs, fittedRect, pasteContent,
  plainParagraphs } from './peerlessPaste';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

test('inline formatting becomes run styles and links', () => {
  const pasted = htmlToPaste('<meta charset="utf-8"><p>Plain <b>bold</b> <i>italic</i> <u>under</u> <s>gone</s> ' +
    '<span style="color: rgb(255, 0, 0); font-size: 18pt; font-family: &quot;Georgia&quot;, serif">red</span> ' +
    '<a href="https://example.com/a">link</a> <a href="javascript:alert(1)">bad</a></p>');
  expect(pasted?.text).toBe('Plain bold italic under gone red link bad');
  const runs = pasted!.paragraphs[0]!.runs;
  expect(runs.find((run) => run.text === 'bold')?.style).toEqual({ bold: true });
  expect(runs.find((run) => run.text === 'italic')?.style).toEqual({ italic: true });
  expect(runs.find((run) => run.text === 'under')?.style).toEqual({ underline: 'sng' });
  expect(runs.find((run) => run.text === 'gone')?.style).toEqual({ strike: 'sngStrike' });
  expect(runs.find((run) => run.text === 'red')?.style).toEqual({ color: '#ff0000', fontSizePt: 18, fontFamily: 'Georgia' });
  expect(runs.find((run) => run.text === 'link')).toEqual({ text: 'link', link: 'https://example.com/a' });
  expect(runs.find((run) => run.text.includes('bad'))?.link).toBeUndefined();
});

test('blocks, breaks and lists become paragraphs with list kinds and levels', () => {
  const pasted = htmlToPaste('<h1>Title</h1><div><p>One<br>Two</p></div><p>Three</p>' +
    '<ul><li>Bullet<ul><li>Nested</li></ul></li></ul><ol><li>First</li><li><p>Second</p></li></ol>' +
    '<script>ignored()</script><style>p{}</style>');
  expect(pasted?.paragraphs.map((paragraph) => [paragraph.runs.map((run) => run.text).join(''), paragraph.list ?? null,
    paragraph.level ?? 0])).toEqual([
    ['Title', null, 0], ['One', null, 0], ['Two', null, 0], ['Three', null, 0],
    ['Bullet', 'bullet', 0], ['Nested', 'bullet', 1], ['First', 'number', 0], ['Second', 'number', 0],
  ]);
  expect(pasted!.paragraphs[0]!.runs[0]!.style).toEqual({ bold: true, fontSizePt: 24 });
  expect(pasted!.text).toBe('Title\nOne\nTwo\nThree\nBullet\nNested\nFirst\nSecond');
});

test('whitespace collapses outside pre, blank lines from breaks stay, and empty pastes are null', () => {
  expect(htmlToPaste('<p>  a \n\n  b  </p>')?.text).toBe('a b');
  expect(htmlToPaste('<p>a<br><br>b</p>')?.paragraphs.map((paragraph) => paragraph.runs.length)).toEqual([1, 0, 1]);
  expect(htmlToPaste('<pre>x  y\nz</pre>')?.text).toBe('x  y\nz');
  expect(htmlToPaste('<p>a&nbsp;&nbsp;b</p>')?.text).toBe('a  b');
  expect(htmlToPaste('<p>   </p><img src="x.png">')).toBeNull();
  expect(htmlToPaste('<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>')?.text).toBe('a\tb\nc\td');
  expect(htmlToPaste('<p>x\u0001y</p>')?.text).toBe('xy');
});

test('styles that turn formatting off and nested formats combine', () => {
  const pasted = htmlToPaste('<b>bold <span style="font-weight: normal">plain</span> <i>both</i></b>' +
    '<font color="blue" size="5" face="Arial">old</font>');
  const runs = pasted!.paragraphs[0]!.runs;
  expect(runs.find((run) => run.text === 'plain')?.style).toEqual({ bold: false });
  expect(runs.find((run) => run.text === 'both')?.style).toEqual({ bold: true, italic: true });
  expect(runs.find((run) => run.text === 'old')?.style).toEqual({ color: '#0000ff', fontSizePt: 18, fontFamily: 'Arial' });
});

test('css colors and sizes the editor keeps', () => {
  expect(cssColor('#ABC')).toBe('#aabbcc');
  expect(cssColor('rgb(1, 2, 3)')).toBe('#010203');
  expect(cssColor('rgba(1, 2, 3, 0)')).toBeUndefined();
  expect(cssColor('currentcolor')).toBeUndefined();
  expect(cssPoints('16px', undefined)).toBe(12);
  expect(cssPoints('2em', 10)).toBe(20);
  expect(cssPoints('9999pt', undefined)).toBe(400);
  expect(cssPoints('large', undefined)).toBeUndefined();
});

test('pasted pictures fit inside the slide without growing, and plain text keeps its lines', () => {
  const frame = { width: 1280, height: 720 };
  const size = { width: 12_192_000, height: 6_858_000 };
  expect(fittedRect(640, 360, frame, size)).toEqual({ x: 3_048_000, y: 1_714_500, width: 6_096_000, height: 3_429_000 });
  const big = fittedRect(2560, 720, frame, size);
  expect(big.width).toBe(12_192_000);
  expect(big.height).toBe(3_429_000);
  expect(big.y).toBe(1_714_500);
  expect(plainParagraphs('a\r\nb\n\nc')).toEqual([{ runs: [{ text: 'a' }] }, { runs: [{ text: 'b' }] }, { runs: [] },
    { runs: [{ text: 'c' }] }]);
});

const translate = (key: string) => `message:${key}`;
const png = () => new File([new Uint8Array([1])], 'image.png', { type: 'image/png' });

test('text or HTML wins over an image, as PowerPoint pastes what Word, Excel and pages copy', () => {
  const fromWord = pasteContent({ files: [png()], html: '<p><b>Cell</b> text</p>', text: 'Cell text' }, translate);
  expect(fromWord).toMatchObject({ kind: 'text', text: 'Cell text' });
  expect(fromWord?.kind === 'text' && fromWord.rich?.[0]?.runs[0]).toEqual({ text: 'Cell', style: { bold: true } });
  expect(pasteContent({ files: [png()], html: '', text: 'Plain' }, translate)).toEqual({ kind: 'text', text: 'Plain',
    rich: null });
  const svg = new File(['<svg/>'], 'drawing.svg', { type: 'image/svg+xml' });
  expect(pasteContent({ files: [svg], html: '', text: 'Caption' }, translate)).toMatchObject({ kind: 'text', text: 'Caption' });
  const image = png();
  expect(pasteContent({ files: [image], html: '<img src="x.png">', text: '' }, translate)).toEqual({ kind: 'picture',
    file: image });
  expect(pasteContent({ files: [image], html: '<p> </p>', text: '\r\n' }, translate)).toEqual({ kind: 'picture', file: image });
  expect(pasteContent({ files: [image], html: '<p>Kept</p>', text: 'Kept' }, translate, true)).toEqual({ kind: 'text',
    text: 'Kept', rich: null });
  expect(pasteContent({ files: [], html: '', text: '' }, translate)).toBeNull();
});

test('HTML past the size it reads pastes as plain text, or is refused without any', () => {
  const html = `<p>${'x'.repeat(MAX_PASTED_HTML_CHARS)}</p>`;
  expect(pasteContent({ files: [], html, text: 'short' }, translate)).toEqual({ kind: 'text', text: 'short', rich: null });
  expect(() => pasteContent({ files: [], html, text: '' }, translate)).toThrow(PeerlessPasteError);
});

test('paragraphs and runs past what the editor inserts at once are refused with a message', () => {
  expect(() => checkPastedParagraphs(plainParagraphs('a\n'.repeat(9_999)), translate)).not.toThrow();
  let refused: unknown;
  try { checkPastedParagraphs(plainParagraphs('a\n'.repeat(10_000)), translate); } catch (error) { refused = error; }
  expect(refused).toBeInstanceOf(PeerlessPasteError);
  expect(refused).toMatchObject({ key: 'paste.textTooLong', message: 'message:paste.textTooLong' });
  const wide = [{ runs: Array.from({ length: 10_001 }, (_, index) => ({ text: String(index) })) }];
  expect(() => checkPastedParagraphs(wide, translate)).toThrow(PeerlessPasteError);
  const many = Array.from({ length: 6 }, () => ({ runs: Array.from({ length: 9_000 }, () => ({ text: 'r' })) }));
  expect(() => checkPastedParagraphs(many, translate)).toThrow(PeerlessPasteError);
});
