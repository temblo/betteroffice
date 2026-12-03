import type { PositionedTextLine, SlideDisplayList, SlidePrimitive, TextBoxPrimitive, TextLinkTarget } from '@betteroffice/pptx';

/** Where a link's text sits on the slide, in slide pixels. */
export interface SlideLinkHotspot {
  x: number;
  y: number;
  width: number;
  height: number;
  target: TextLinkTarget;
}

function identity(primitive: SlidePrimitive): boolean {
  const transform = primitive.transform;
  return !transform || (!transform.rotationDeg && !transform.flipH && !transform.flipV);
}

function boxes(primitives: readonly SlidePrimitive[], out: TextBoxPrimitive[]): TextBoxPrimitive[] {
  for (const primitive of primitives) {
    if (!identity(primitive)) continue;
    if (primitive.kind === 'textBox') out.push(primitive);
    else if (primitive.kind === 'table' || primitive.kind === 'chart') boxes(primitive.primitives ?? [], out);
  }
  return out;
}

function xAt(line: PositionedTextLine, position: number, fallback: number): number {
  return line.caretStops.find((stop) => stop.position === position)?.x ?? fallback;
}

/**
 * The rectangles of every linked span the slide draws, one per line it covers. Text in rotated
 * or flipped boxes has none.
 */
export function slideLinkHotspots(list: SlideDisplayList): SlideLinkHotspot[] {
  const hotspots: SlideLinkHotspot[] = [];
  for (const box of boxes(list.primitives, [])) {
    let offset = 0;
    for (const paragraph of box.paragraphs) {
      const start = offset;
      offset += paragraph.runs.reduce((length, run) => length + run.text.length, 0) + 1;
      for (const link of paragraph.links ?? []) {
        const from = start + link.start;
        const to = start + link.end;
        for (const line of box.lines) {
          let left = Infinity;
          let right = -Infinity;
          for (const run of line.runs) {
            const begin = Math.max(run.start, from);
            const end = Math.min(run.end, to);
            if (begin >= end) continue;
            left = Math.min(left, xAt(line, begin, run.x));
            right = Math.max(right, xAt(line, end, run.x + run.width));
          }
          if (right > left) hotspots.push({ x: left, y: line.y, width: right - left, height: line.height, target: link.target });
        }
      }
    }
  }
  return hotspots;
}
