import type { ShapeRect, ShapeSnapshot, SlideSnapshot } from '../types';
import { IDENTITY, multiply, type ShapeMatrix } from './commandParentSpace';

export const MIN_SHAPE_SIZE_EMU = 76_200;

export function findShape(shapes: ShapeSnapshot[], shapeId: string): ShapeSnapshot | null {
  for (const shape of shapes) {
    if (shape.id === shapeId) return shape;
    const child = findShape(shape.children, shapeId);
    if (child) return child;
  }
  return null;
}

export function findTopLevelShape(slide: SlideSnapshot, shapeId: string): ShapeSnapshot | null {
  for (const shape of slide.shapes) {
    if (shape.id === shapeId || findShape(shape.children, shapeId)) return shape;
  }
  return null;
}

/** A straight line or straight connector, which may have no width or no height. */
export function isLineShape(shape: ShapeSnapshot): boolean {
  return shape.kind === 'shape' && (shape.geometry === 'line' || shape.geometry === 'straightConnector1');
}

/** The shapes from the top of the slide down to `shapeId`. */
export function shapePath(shapes: ShapeSnapshot[], shapeId: string): ShapeSnapshot[] | null {
  for (const shape of shapes) {
    if (shape.id === shapeId) return [shape];
    const below = shapePath(shape.children, shapeId);
    if (below) return [shape, ...below];
  }
  return null;
}

/** How the last shape of `path` is drawn turned and flipped, its groups composed in. */
export function drawnOrientation(path: readonly ShapeSnapshot[]): { rotationDeg: number; flipH: boolean; flipV: boolean } {
  let rotation = 0;
  let flipH = false;
  let flipV = false;
  for (const shape of path) {
    const own = shape.inherited?.rotationDeg ?? shape.rotationDeg;
    rotation += flipH !== flipV ? -own : own;
    flipH = flipH !== (shape.inherited?.flipH ?? shape.flipH);
    flipV = flipV !== (shape.inherited?.flipV ?? shape.flipV);
  }
  return { rotationDeg: ((rotation % 360) + 360) % 360, flipH, flipV };
}

export function effectiveShapeRect(shape: ShapeSnapshot): ShapeRect | null {
  if (shape.width > 0 && shape.height > 0 ||
    isLineShape(shape) && shape.width >= 0 && shape.height >= 0 && shape.width + shape.height > 0) {
    return { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
  }
  const inherited = shape.inherited;
  if (!inherited || inherited.width <= 0 || inherited.height <= 0) return null;
  return {
    x: inherited.x,
    y: inherited.y,
    width: inherited.width,
    height: inherited.height,
  };
}

export function canMoveShape(shape: ShapeSnapshot): boolean {
  return effectiveShapeRect(shape) !== null;
}

/** Turned and flipped shapes resize along their own axes. */
export function canResizeShape(shape: ShapeSnapshot): boolean {
  return canMoveShape(shape);
}

/** Where a group puts its children: child space scaled onto its rectangle, then flipped and turned about its center. */
function groupMatrix(group: ShapeSnapshot): ShapeMatrix | null {
  const rect = effectiveShapeRect(group);
  if (!rect) return null;
  const child = group.childRect ?? rect;
  if (child.width <= 0 || child.height <= 0) return null;
  const sx = rect.width / child.width;
  const sy = rect.height / child.height;
  const scale: ShapeMatrix = [sx, 0, 0, sy, rect.x - child.x * sx, rect.y - child.y * sy];
  const turn = ((group.inherited?.rotationDeg ?? group.rotationDeg) * Math.PI) / 180;
  const fx = (group.inherited?.flipH ?? group.flipH) ? -1 : 1;
  const fy = (group.inherited?.flipV ?? group.flipV) ? -1 : 1;
  const cos = Math.cos(turn);
  const sin = Math.sin(turn);
  const cx = rect.x + rect.width / 2;
  const cy = rect.y + rect.height / 2;
  const m: ShapeMatrix = [cos * fx, sin * fx, -sin * fy, cos * fy, 0, 0];
  m[4] = cx - (m[0] * cx + m[2] * cy);
  m[5] = cy - (m[1] * cx + m[3] * cy);
  return multiply(m, scale);
}

/** How the groups above the last shape of `path` place its own coordinates on the slide, `null` at the top. */
export function parentSpace(path: readonly ShapeSnapshot[]):
  { matrix: ShapeMatrix; rotationDeg: number; mirrored: boolean } | null {
  if (path.length < 2) return null;
  let matrix = IDENTITY;
  for (const group of path.slice(0, -1)) {
    const own = groupMatrix(group);
    if (!own) return null;
    matrix = multiply(matrix, own);
  }
  const orientation = drawnOrientation(path.slice(0, -1));
  return { matrix, rotationDeg: orientation.rotationDeg, mirrored: orientation.flipH !== orientation.flipV };
}
