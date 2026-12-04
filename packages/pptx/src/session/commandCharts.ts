import type { PresentationHandle } from '../wasm/loader';
import type { PresentationCommandMutation } from './commandProtocol';
import { findShape } from './commandShapes';
import type { ChartTable, SlideSnapshot } from '../types';

export const MAX_CHART_SERIES = 255;
export const MAX_CHART_TABLE_CELLS = 10_000;
export const MAX_CHART_LABEL = 1024;

function plainObject(value: unknown, keys: readonly string[]): value is Record<string, unknown> {
  return Boolean(value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every((key) => keys.includes(key)));
}

/** Whether `value` is a chart table the engine takes for a chart whose part holds `sourceSeries` series. */
export function validChartTable(value: unknown, sourceSeries: number,
  text: (value: unknown, limit?: number) => value is string): value is ChartTable {
  if (!plainObject(value, ['categories', 'series'])) return false;
  const { categories, series } = value;
  if (!Array.isArray(categories) || !Array.isArray(series) || !categories.length || !series.length ||
    series.length > MAX_CHART_SERIES || categories.length * series.length > MAX_CHART_TABLE_CELLS ||
    !categories.every((category) => text(category, MAX_CHART_LABEL))) return false;
  const sources = new Set<number>();
  return series.every((entry) => {
    if (!plainObject(entry, ['name', 'values', 'source']) || !text(entry.name, MAX_CHART_LABEL) ||
      !Array.isArray(entry.values) || entry.values.length !== categories.length ||
      !entry.values.every((point) => point === null || typeof point === 'number' && Number.isFinite(point))) return false;
    if (entry.source === undefined) return true;
    if (!Number.isSafeInteger(entry.source) || (entry.source as number) < 0 ||
      (entry.source as number) >= sourceSeries || sources.has(entry.source as number)) return false;
    sources.add(entry.source as number);
    return true;
  });
}

/**
 * The invocation of `setChartData`, `null` for a refused one, `undefined` for other methods. The
 * chart's own data is read first, so charts whose data cannot be edited refuse here.
 */
export function prepareChart(handle: PresentationHandle, slide: SlideSnapshot, mutation: PresentationCommandMutation,
  text: (value: unknown, limit?: number) => value is string): (() => unknown) | null | undefined {
  if (mutation.method !== 'setChartData') return undefined;
  const [, shapeId, table] = mutation.args as unknown[];
  if (mutation.args.length !== 3 || typeof shapeId !== 'string') return null;
  const shape = findShape(slide.shapes, shapeId);
  if (!shape || shape.kind !== 'graphicFrame') return null;
  let current;
  try { current = handle.chartData(slide.id, shape.id); } catch { return null; }
  if (current.refusal || !validChartTable(table, current.sourceSeries, text)) return null;
  return () => handle.setChartData(slide.id, shape.id, table);
}
