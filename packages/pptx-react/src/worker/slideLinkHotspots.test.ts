import { expect, test } from 'bun:test';
import type { PositionedTextRun, SlideDisplayList, TextBoxPrimitive } from '@betteroffice/pptx';
import { slideLinkHotspots } from './slideLinkHotspots';

function run(text: string, start: number, x: number, width: number): PositionedTextRun {
  return { text, start, end: start + text.length, x, width, fontId: 0, fontFamily: 'Arial', fontSizePx: 20,
    bold: false, italic: false, underline: false, color: '#000000', glyphs: [] };
}

function box(transform?: TextBoxPrimitive['transform']): TextBoxPrimitive {
  return {
    kind: 'textBox', objectId: 1, shapeId: 'shape', storyId: 'story', x: 0, y: 0, w: 400, h: 100, anchor: 'top',
    ...(transform ? { transform } : {}),
    paragraphs: [
      { level: 0, runs: [{ text: 'Visit our site', fontFamily: 'Arial', fontSizePt: 15, color: '#000000' }],
        links: [{ start: 6, end: 14, target: { kind: 'url', href: 'https://example.com' } }] },
      { level: 0, runs: [{ text: 'Next', fontFamily: 'Arial', fontSizePt: 15, color: '#000000' }],
        links: [{ start: 0, end: 4, target: { kind: 'slideId', slideId: 'slide:2' } }] },
    ],
    lines: [
      { x: 10, y: 5, width: 140, height: 24, baseline: 22, start: 0, end: 14,
        runs: [run('Visit ', 0, 10, 60), run('our site', 6, 70, 80)],
        caretStops: [{ position: 6, x: 70 }, { position: 14, x: 150 }] },
      { x: 10, y: 29, width: 40, height: 24, baseline: 46, start: 15, end: 19,
        runs: [run('Next', 15, 10, 40)], caretStops: [] },
    ],
  } as TextBoxPrimitive;
}

function list(primitive: TextBoxPrimitive): SlideDisplayList {
  return { width: 960, height: 540, primitives: [primitive] } as unknown as SlideDisplayList;
}

test('links become one hotspot per line they cover', () => {
  expect(slideLinkHotspots(list(box()))).toEqual([
    { x: 70, y: 5, width: 80, height: 24, target: { kind: 'url', href: 'https://example.com' } },
    { x: 10, y: 29, width: 40, height: 24, target: { kind: 'slideId', slideId: 'slide:2' } },
  ]);
});

test('rotated text gets no hotspots', () => {
  expect(slideLinkHotspots(list(box({ rotationDeg: 30 })))).toEqual([]);
});
