import { cumsum } from 'd3-array';
import { millisecondsInDay, millisecondsInHour, millisecondsInMinute, millisecondsInSecond, millisecondsInWeek } from 'date-fns/constants';
import { parseISO } from 'date-fns/parseISO';
import type { AggregateFunc, ChartConfig, ChartRateTimeUnit, DateFeature, Row } from './types';
import { applyColumnExpression, applyDateFeature, parseColumnExpression, stripFeature } from './columnExpressions';
import type { ColumnPath } from './columnExpressions';

// ── Row filtering ─────────────────────────────────────────────────────────────

export function applyChartFilter(
  rows: Row[],
  filters: { column: string; values: string[] }[],
  resolve: (table: string, row: Row, path: string) => string,
  table: string,
): Row[] {
  let result = rows;
  for (const { column, values } of filters) {
    if (!column || values.length === 0) continue;
    const lower = values.map(v => v.toLowerCase());
    result = result.filter(row => lower.includes(applyColumnExpression(resolve(table, row, stripFeature(column)), column).trim().toLowerCase()));
  }
  return result;
}

// ── Aggregation ──────────────────────────────────────────────────────────────

function toNum(v: unknown): number {
  const n = Number(v);
  return Number.isNaN(n) ? 0 : n;
}

interface Aggregate {
  value: number;
  count: number;
}

function addToAggregate(group: Aggregate, value: number, kind: AggregateFunc) {
  if (group.count++ === 0) {
    group.value = value;
    return;
  }
  switch (kind) {
    case 'sum':
    case 'avg': group.value += value; break;
    case 'min': group.value = Math.min(group.value, value); break;
    case 'max': group.value = Math.max(group.value, value); break;
  }
}

function addValue<K>(groups: Map<K, Aggregate>, key: K, value: number, kind: AggregateFunc) {
  let group = groups.get(key);
  if (!group) {
    group = { value: 0, count: 0 };
    groups.set(key, group);
  }
  addToAggregate(group, value, kind);
}

function aggregateValue(group: Aggregate | undefined, kind: AggregateFunc): number {
  if (!group?.count) return 0;
  if (kind === 'count') return group.count;
  if (kind === 'avg') return group.value / group.count;
  return group.value;
}

export interface ChartDatum {
  x: string;
  values: (number | null)[];
}

// MONTH_ORDER maps locale month names (any locale) to their 1-based number for sorting
const MONTH_ORDER: Record<string, number> = {};
for (let m = 0; m < 12; m++) {
  const name = new Date(2000, m, 1).toLocaleString('default', { month: 'long' }).toLowerCase();
  MONTH_ORDER[name] = m + 1;
}
const DOW_ORDER: Record<string, number> = {};
for (let d = 0; d < 7; d++) {
  const date = new Date(2000, 0, 2 + d); // Jan 2 2000 = Sunday
  const name = date.toLocaleString('default', { weekday: 'long' }).toLowerCase();
  DOW_ORDER[name] = d;
}

/**
 * Returns a sort key for a dimension value.
 * For date features where lexical order is wrong (month name, dayofweek,
 * yearmonth) this returns a zero-padded numeric key so localeCompare gives
 * chronological order.
 */
export function dimSortKey(val: string, dim: string): string {
  if (!val) return '';
  if (dim.endsWith(':yearmonth')) return val; // already YYYY-MM-01
  if (dim.endsWith(':month')) {
    const n = MONTH_ORDER[val.toLowerCase()];
    return n !== undefined ? String(n).padStart(2, '0') : val.toLowerCase();
  }
  if (dim.endsWith(':dayofweek')) {
    const n = DOW_ORDER[val.toLowerCase()];
    return n !== undefined ? String(n) : val.toLowerCase();
  }
  // year, quarter, monthnum, week, day, hour — raw value is already zero-padded or ISO
  return val.toLowerCase();
}

function makeExtractor(
  tableName: string,
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
  stripRefSuffix: boolean,
) {
  const featureCache = new Map<string, string>();
  const rowCache = new WeakMap<Row, Map<string, string>>();
  return (row: Row, expr: { col: string; feature: DateFeature | null }): string => {
    let perRow = rowCache.get(row);
    if (!perRow) { perRow = new Map(); rowCache.set(row, perRow); }
    const cacheKey = expr.feature ? `${expr.col}:${expr.feature}` : expr.col;
    const cached = perRow.get(cacheKey);
    if (cached !== undefined) return cached;
    const raw = resolveColumnPath(tableName, row, expr.col);
    let result: string;
    if (!raw) result = '';
    else if (!expr.feature) result = stripRefSuffix && raw.includes(' · ') ? raw.split(' · ')[0] : raw;
    else {
      const featureKey = `${expr.feature}\0${raw}`;
      let hit = featureCache.get(featureKey);
      if (hit === undefined) { hit = applyDateFeature(raw, expr.feature); featureCache.set(featureKey, hit); }
      result = hit;
    }
    perRow.set(cacheKey, result);
    return result;
  };
}

export type RateXAxisKind = 'number' | 'date';

const DEFAULT_RATE_TIME_UNIT = { value: 'day', label: 'Days', milliseconds: millisecondsInDay } as const;
export const RATE_TIME_UNITS: ReadonlyArray<{ value: ChartRateTimeUnit; label: string; milliseconds: number }> = [
  { value: 'second', label: 'Seconds', milliseconds: millisecondsInSecond },
  { value: 'minute', label: 'Minutes', milliseconds: millisecondsInMinute },
  { value: 'hour', label: 'Hours', milliseconds: millisecondsInHour },
  DEFAULT_RATE_TIME_UNIT,
  { value: 'week', label: 'Weeks', milliseconds: millisecondsInWeek },
];

interface RateStep {
  axis: RateXAxisKind;
  size: number;
  unitSize: number;
  label: string;
}

function getRateStep(axis: RateXAxisKind, config: ChartConfig): RateStep {
  const configuredSize = config.rateXStep?.size ?? 1;
  const size = Number.isFinite(configuredSize) && configuredSize > 0 ? configuredSize : 1;
  const timeUnit = axis === 'date'
    ? RATE_TIME_UNITS.find(unit => unit.value === config.rateXStep?.unit) ?? DEFAULT_RATE_TIME_UNIT
    : undefined;
  const unit = timeUnit?.value ?? 'X unit';
  return {
    axis,
    size,
    unitSize: timeUnit?.milliseconds ?? 1,
    label: size === 1 ? unit : `${size.toLocaleString(undefined, { maximumSignificantDigits: 15 })} ${unit}s`,
  };
}

export function getRateXAxisKind(xColumn: string, columns: ColumnPath[]): RateXAxisKind | undefined {
  const { col, feature } = parseColumnExpression(xColumn);
  const type = columns.find(column => column.path === col)?.type;
  if (type === 'date' || type === 'datetime') {
    if (!feature || feature === 'year' || feature === 'yearmonth') return 'date';
  } else if (!feature && (type === 'integer' || type === 'decimal' || type === 'calculated')) {
    return 'number';
  }
}

function rateXPosition(label: string, kind: RateXAxisKind, feature: DateFeature | null): number {
  if (!label.trim()) return NaN;
  if (kind === 'number') return Number(label);

  const iso = feature === 'year' ? `${label}-01-01` : label;
  const dateOnly = /^\d{4}-\d{2}-\d{2}$/.test(iso);
  return parseISO(dateOnly ? `${iso}T00:00:00Z` : iso).getTime();
}

function aggregateData(
  rows: Row[],
  xCol: string,
  yCol: string,
  agg: AggregateFunc,
  groupBy: string | undefined,
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
  tableName: string,
  allRows?: Row[], // full unfiltered rows — used to determine complete X domain
  rateStep?: RateStep,
): { data: ChartDatum[]; seriesKeys: string[] } {
  if (!xCol) return { data: [], seriesKeys: [] };

  const xExpr = parseColumnExpression(xCol);
  const groupExpr = groupBy ? parseColumnExpression(groupBy) : null;
  const extractValue = makeExtractor(tableName, resolveColumnPath, false);
  const domain = new Map<string | number, string>();
  const getX = (row: Row) => {
    const label = extractValue(row, xExpr);
    const key = rateStep ? rateXPosition(label, rateStep.axis, xExpr.feature) : label;
    if (typeof key === 'number' && !Number.isFinite(key)) return undefined;
    if (!domain.has(key)) domain.set(key, label);
    return key;
  };
  for (const row of allRows ?? rows) getX(row);

  const ungroupedKey = yCol || 'value';
  const keys = new Set(groupExpr ? [] : [ungroupedKey]);
  const groups = new Map<string | number, Map<string, Aggregate>>();
  for (const row of rows) {
    const x = getX(row);
    if (x === undefined) continue;
    const raw = agg === 'count' ? '' : resolveColumnPath(tableName, row, yCol);
    const value = agg === 'count' ? 1 : rateStep ? Number(raw.trim() || NaN) : toNum(raw);
    if (rateStep && !Number.isFinite(value)) continue;
    const series = groupExpr ? extractValue(row, groupExpr) : ungroupedKey;
    keys.add(series);
    let bucket = groups.get(x);
    if (!bucket) {
      bucket = new Map();
      groups.set(x, bucket);
    }
    addValue(bucket, series, value, agg);
  }

  const xOrder = [...domain.entries()];
  if (rateStep) xOrder.sort(([a], [b]) => Number(a) - Number(b));
  else if (xExpr.feature) xOrder.sort(([, a], [, b]) => dimSortKey(a, xCol).localeCompare(dimSortKey(b, xCol)));

  const seriesKeys = [...keys];
  const previous = new Map<string, { x: number; y: number }>();
  const data = xOrder.map(([x, label]) => ({
    x: label,
    values: seriesKeys.map(series => {
      const group = groups.get(x)?.get(series);
      const y = aggregateValue(group, agg);
      if (!rateStep || typeof x === 'string') return y;
      if (!group || !Number.isFinite(y)) return null;

      const prior = previous.get(series);
      previous.set(series, { x, y });
      if (!prior) return null;
      const steps = (x - prior.x) / rateStep.unitSize / rateStep.size;
      const rate = (y - prior.y) / steps;
      return Number.isFinite(rate) ? rate : null;
    }),
  }));
  return { data, seriesKeys };
}

export function hasChartAxes(type: ChartConfig['type']): boolean {
  return type !== 'pie' && type !== 'table';
}

export function getChartYTransform(config: ChartConfig): 'value' | 'cumulative' | 'rate' {
  if (!hasChartAxes(config.type)) return 'value';
  return config.yTransform ?? (config.cumulativeY ? 'cumulative' : 'value');
}

interface PlotDataOptions {
  allRows?: Row[];
  getColumnPaths: (tableName: string) => ColumnPath[];
}

export function buildPlotData(
  config: ChartConfig,
  rows: Row[],
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
  { allRows, getColumnPaths }: PlotDataOptions,
): { data: ChartDatum[]; seriesKeys: string[]; rateUnit?: string } {
  if (config.type === 'table') return { data: [], seriesKeys: [] };
  const transform = getChartYTransform(config);
  const rateAxis = transform === 'rate' ? getRateXAxisKind(config.xColumn, getColumnPaths(config.table)) : undefined;
  if (transform === 'rate' && !rateAxis) return { data: [], seriesKeys: [] };
  const rateStep = rateAxis ? getRateStep(rateAxis, config) : undefined;

  const { data, seriesKeys } = aggregateData(
    rows, config.xColumn, config.yColumn, config.aggregate, config.groupBy,
    resolveColumnPath, config.table, allRows, rateStep,
  );

  if (transform === 'cumulative') {
    seriesKeys.forEach((_, seriesIndex) => {
      const totals = cumsum(data, point => point.values[seriesIndex]);
      data.forEach((point, pointIndex) => {
        point.values[seriesIndex] = totals[pointIndex];
      });
    });
  }

  return { data, seriesKeys, rateUnit: rateStep?.label };
}

// ── Pivot table data builder ─────────────────────────────────────────────────

interface PivotResult {
  rowDims: string[];        // display labels for row dimension headers
  colDims: string[];        // display labels for column dimension headers
  rowKeys: string[][];      // unique combos of row dimension values, in order
  colKeys: string[][];      // unique combos of col dimension values, in order (empty if no colDims)
  cells: Map<string, number>; // `rowJoined\1colJoined` -> aggregated value
  rowTotals: Map<string, number>; // rowJoined -> row total
  colTotals: Map<string, number>; // colJoined -> col total
  grandTotal: number;
}

export function buildPivotTable(
  rows: Row[],
  rowDims: string[],
  colDims: string[],
  yCol: string,
  agg: AggregateFunc,
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
  tableName: string,
): PivotResult {
  const extractVal = makeExtractor(tableName, resolveColumnPath, true);

  const rowExprs = rowDims.map(parseColumnExpression);
  const colExprs = colDims.map(parseColumnExpression);

  const rowKeyOrder: string[] = [];
  const rowKeyMap = new Map<string, string[]>();
  const colKeyOrder: string[] = [];
  const colKeyMap = new Map<string, string[]>();
  const cellAggregates = new Map<string, Aggregate>();
  const rowAggregates = new Map<string, Aggregate>();
  const colAggregates = new Map<string, Aggregate>();
  const overall: Aggregate = { value: 0, count: 0 };

  for (const row of rows) {
    const rowVals = rowExprs.map(e => extractVal(row, e));
    const colVals = colExprs.map(e => extractVal(row, e));
    const rowJoined = rowVals.join('\0');
    const colJoined = colVals.join('\0');

    if (!rowKeyMap.has(rowJoined)) { rowKeyOrder.push(rowJoined); rowKeyMap.set(rowJoined, rowVals); }
    if (colExprs.length > 0 && !colKeyMap.has(colJoined)) { colKeyOrder.push(colJoined); colKeyMap.set(colJoined, colVals); }

    const value = agg === 'count' ? 1 : toNum(yCol ? resolveColumnPath(tableName, row, yCol) : '');
    const cellKey = `${rowJoined}\x01${colJoined}`;
    addValue(cellAggregates, cellKey, value, agg);
    addValue(rowAggregates, rowJoined, value, agg);
    if (colExprs.length > 0) addValue(colAggregates, colJoined, value, agg);
    addToAggregate(overall, value, agg);
  }

  const totals = (groups: Map<string, Aggregate>) =>
    new Map([...groups].map(([key, group]) => [key, aggregateValue(group, agg)]));
  const cells = totals(cellAggregates);
  const rowTotals = totals(rowAggregates);
  const colTotals = totals(colAggregates);
  const grandTotal = aggregateValue(overall, agg);

  // Derive display labels for dimension headers (strip :feature suffix for header)
  const dimLabel = (d: string) => d.includes(':') ? d.split(':')[0] : d;

  return {
    rowDims: rowDims.map(dimLabel),
    colDims: colDims.map(dimLabel),
    rowKeys: rowKeyOrder.map(k => rowKeyMap.get(k)!),
    colKeys: colKeyOrder.map(k => colKeyMap.get(k)!),
    cells,
    rowTotals,
    colTotals,
    grandTotal,
  };
}
