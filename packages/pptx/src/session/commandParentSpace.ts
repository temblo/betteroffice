import type { ShapeRect } from '../types';

/** An affine map `[a, b, c, d, e, f]`: (x, y) goes to (a·x + c·y + e, b·x + d·y + f). */
export type ShapeMatrix = [number, number, number, number, number, number];

export const IDENTITY: ShapeMatrix = [1, 0, 0, 1, 0, 0];

export function multiply(outer: ShapeMatrix, inner: ShapeMatrix): ShapeMatrix {
  const [a, b, c, d, e, f] = outer;
  const [g, h, i, j, k, l] = inner;
  return [a * g + c * h, b * g + d * h, a * i + c * j, b * i + d * j, a * k + c * l + e, b * k + d * l + f];
}

export function invertMatrix([a, b, c, d, e, f]: ShapeMatrix): ShapeMatrix | null {
  const det = a * d - b * c;
  if (!Number.isFinite(det) || Math.abs(det) < 1e-12) return null;
  return [d / det, -b / det, -c / det, a / det, (c * f - d * e) / det, (b * e - a * f) / det];
}

export function applyMatrix([a, b, c, d, e, f]: ShapeMatrix, x: number, y: number): { x: number; y: number } {
  return { x: a * x + c * y + e, y: b * x + d * y + f };
}

/** A slide vector in EMU as the same vector in a group's space; unchanged at the top of the slide. */
export function parentVector(space: { matrix: ShapeMatrix } | undefined, x: number, y: number): { x: number; y: number } {
  const inverse = space && invertMatrix(space.matrix);
  return inverse ? { x: inverse[0] * x + inverse[2] * y, y: inverse[1] * x + inverse[3] * y } : { x, y };
}

/** A slide point in EMU as the same point in a group's space; unchanged at the top of the slide. */
export function parentPoint(space: { matrix: ShapeMatrix } | undefined, x: number, y: number): { x: number; y: number } {
  const inverse = space && invertMatrix(space.matrix);
  return inverse ? applyMatrix(inverse, x, y) : { x, y };
}

/** The rotation a shape keeps for its groups to draw it turned by `visual` degrees. */
export function ownRotation(space: { rotationDeg: number; mirrored: boolean } | undefined, visual: number): number {
  const own = space ? space.mirrored ? space.rotationDeg - visual : visual - space.rotationDeg : visual;
  return ((own % 360) + 360) % 360;
}

/** Whether a group's space keeps shapes upright on the slide: scaled and moved, never turned or mirrored. */
export function uprightSpace(space: { matrix: ShapeMatrix }): boolean {
  const [a, b, c, d] = space.matrix;
  return a > 0 && d > 0 && Math.abs(b) < 1e-9 && Math.abs(c) < 1e-9;
}

/** A rectangle of a group's space as the box it covers on the slide, in EMU. */
export function slideBox(space: { matrix: ShapeMatrix } | undefined, rect: ShapeRect): ShapeRect {
  if (!space) return rect;
  const corners = [[rect.x, rect.y], [rect.x + rect.width, rect.y], [rect.x, rect.y + rect.height],
    [rect.x + rect.width, rect.y + rect.height]].map(([x, y]) => applyMatrix(space.matrix, x!, y!));
  const xs = corners.map((point) => point.x);
  const ys = corners.map((point) => point.y);
  const x = Math.min(...xs);
  const y = Math.min(...ys);
  return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
}
