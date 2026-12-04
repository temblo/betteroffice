import { expect, test } from 'bun:test';
import type { PositionedTextLine, SlideDisplayList, TextBoxPrimitive } from '../types';
import { paintSlide, type ShapePaintState } from './canvas';

function recorder() {
  const calls: string[] = [];
  const state = { globalAlpha: 1 };
  const ctx = new Proxy({
    ...state,
    createLinearGradient: () => ({ addColorStop: () => undefined }),
    createRadialGradient: () => ({ addColorStop: () => undefined }),
    fillText: (text: string) => calls.push(`text:${text}`),
    fill: () => calls.push('fill'),
    transform: (...values: number[]) => calls.push(`transform:${values.join(',')}`),
    clip: () => calls.push('clip'),
  } as Record<string, unknown>, {
    get(target, property) {
      if (property === 'globalAlpha') return target.globalAlpha;
      if (property in target) return target[property as string];
      return () => undefined;
    },
    set(target, property, value) {
      if (property === 'globalAlpha') calls.push(`alpha:${value}`);
      target[property as string] = value;
      return true;
    },
  }) as unknown as CanvasRenderingContext2D;
  return { ctx, calls };
}

function line(text: string, start: number, y: number): PositionedTextLine {
  return { x: 0, y, width: 100, height: 20, baseline: y + 16, start, end: start + text.length, caretStops: [],
    runs: [{ text, start, end: start + text.length, x: 0, width: 100, fontId: 0, fontFamily: 'Liberation Sans',
      fontSizePx: 16, bold: false, italic: false, underline: false, color: '#000000', glyphs: [] }] };
}

const box: TextBoxPrimitive = {
  kind: 'textBox', objectId: 2, shapeId: 'body', storyId: 'story:body', x: 0, y: 60, w: 300, h: 100, anchor: 'top',
  paragraphs: [
    { level: 0, runs: [{ text: 'First', fontFamily: 'Liberation Sans', fontSizePt: 12, color: '#000000' }] },
    { level: 0, runs: [{ text: 'Second', fontFamily: 'Liberation Sans', fontSizePt: 12, color: '#000000' }] },
    { level: 1, runs: [{ text: 'Third', fontFamily: 'Liberation Sans', fontSizePt: 12, color: '#000000' }] },
  ],
  lines: [line('First', 0, 60), line('Second', 6, 80), line('Third', 13, 100)],
};

const list: SlideDisplayList = {
  contractVersion: 1, width: 320, height: 180,
  primitives: [
    { kind: 'shape', objectId: 1, shapeId: 'card', name: 'Card', x: 10, y: 10, w: 100, h: 40, geometry: 'rect',
      path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 1, y: 0 }, { type: 'line', x: 1, y: 1 }, { type: 'close' }],
      fill: { kind: 'solid', color: '#325ee6' } },
    box,
  ],
};

test('a hidden shape paints nothing and a faded, moved one paints with its alpha and transform', async () => {
  const hidden = recorder();
  await paintSlide(hidden.ctx, list, 1, 1, { shapeStates: new Map([['card', { hidden: true }]]) });
  expect(hidden.calls.filter((call) => call === 'fill')).toHaveLength(0);
  expect(hidden.calls).toContain('text:First');

  const moved = recorder();
  const state: ShapePaintState = { opacity: 0.5, matrix: [1, 0, 0, 1, 30, 0] };
  await paintSlide(moved.ctx, list, 1, 1, { shapeStates: new Map([['card', state]]) });
  expect(moved.calls).toContain('alpha:0.5');
  expect(moved.calls).toContain('transform:1,0,0,1,30,0');
  expect(moved.calls).toContain('fill');
});

test('paragraph states hide and fade the lines of their paragraphs only', async () => {
  const { ctx, calls } = recorder();
  await paintSlide(ctx, list, 1, 1, { paragraphStates: new Map([['body', new Map<number, ShapePaintState>([
    [1, { hidden: true }], [2, { opacity: 0.25 }]])]]) });
  const texts = calls.filter((call) => call.startsWith('text:'));
  expect(texts).toEqual(['text:First', 'text:Third']);
  expect(calls).toContain('alpha:0.25');
});

test('a clipped state clips before it paints and a zero clip paints nothing', async () => {
  const clipped = recorder();
  await paintSlide(clipped.ctx, list, 1, 1, { shapeStates: new Map([['card', { clip: { x: 10, y: 10, width: 50, height: 40 } }]]) });
  expect(clipped.calls.indexOf('clip')).toBeLessThan(clipped.calls.indexOf('fill'));
  const empty = recorder();
  await paintSlide(empty.ctx, list, 1, 1, { shapeStates: new Map([['card', { clip: { x: 10, y: 10, width: 0, height: 40 } }]]) });
  expect(empty.calls.filter((call) => call === 'fill')).toHaveLength(0);
});
