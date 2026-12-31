import { bisector, cumsum, extent, pairs, sum } from 'd3-array';
import { millisecondsInDay, millisecondsInHour, millisecondsInMinute, millisecondsInSecond, millisecondsInWeek } from 'date-fns/constants';
import { parseISO } from 'date-fns/parseISO';
import { isLeapYear } from 'date-fns/isLeapYear';
import type { AggregateFunc, ChartConfig, ChartRateSmoothing, ChartRateSpan, ChartRateTimeUnit, DateFeature, Row } from './types';
import { applyDateFeature, getFeature, isIntegerDateFeature, MONTH_DAY_YEAR, parseColumnExpression } from './columnExpressions';
import type { ColumnPath } from './columnExpressions';

// ── Aggregation ──────────────────────────────────────────────────────────────

function toNum(v: unknown): number {
  const n = Number(v);
  return Number.isNaN(n) ? 0 : n;
}

interface Aggregate {
  value: number;
  count: number;
  distinct?: Set<string>;
}

function addToAggregate(group: Aggregate, value: number | string, kind: AggregateFunc) {
  // Distinct counts use the original column text, including nonnumeric IDs.
  if (typeof value === 'string') {
    if (value.trim()) (group.distinct ??= new Set()).add(value);
    return;
  }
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

function addValue<K>(groups: Map<K, Aggregate>, key: K, value: number | string, kind: AggregateFunc) {
  let group = groups.get(key);
  if (!group) {
    group = { value: 0, count: 0 };
    groups.set(key, group);
  }
  addToAggregate(group, value, kind);
}

function aggregateValue(group: Aggregate | undefined, kind: AggregateFunc): number {
  if (kind === 'countDistinct') return group?.distinct?.size ?? 0;
  if (!group?.count) return 0;
  if (kind === 'count') return group.count;
  if (kind === 'avg') return group.value / group.count;
  return group.value;
}

export interface ChartDatum {
  x: string | number;
  values: (number | null)[];
}

// Keep each parent's children contiguous so both pies share angular boundaries.
export function splitPieData(data: ChartDatum[]) {
  const childrenByParent = data.map(({ values }, parent) => {
    return values.flatMap((value, series) =>
      value !== null && value > 0 && Number.isFinite(value) ? [{ parent, series, value }] : []);
  });
  const inner = childrenByParent.map(children => sum(children, slice => slice.value));
  const parentOrder = inner.map((_, parent) => parent).sort((a, b) => inner[b] - inner[a]);
  const parentPositions = Array<number>(data.length);
  parentOrder.forEach((parent, position) => { parentPositions[parent] = position; });
  const childOrder = Array<number>(data.length).fill(0);
  const outer = childrenByParent.flat().sort((a, b) =>
    parentPositions[a.parent] - parentPositions[b.parent] || b.value - a.value);
  return {
    inner,
    outer: outer.map(slice => ({
      ...slice,
      rank: childOrder[slice.parent]++,
      count: childrenByParent[slice.parent].length,
    })),
    parentOrder,
  };
}

// Report colors follow the full source domain, while the plotted order remains
// the order produced by aggregation. Only the relevant expression is read here.
export function getReportColorIndices(
  config: ChartConfig,
  sourceRows: Row[],
  data: ChartDatum[],
  seriesKeys: string[],
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
): { indices: number[]; count: number } {
  const expression = config.type === 'pie' ? config.xColumn : config.groupBy;
  if (!expression || !['pie', 'bar', 'line', 'area'].includes(config.type)) {
    return { indices: (config.type === 'pie' ? data : seriesKeys).map((_, index) => index), count: 1 };
  }
  const parsed = parseColumnExpression(expression);
  const extract = makeExtractor(config.table, resolveColumnPath, false);
  const domain = [...new Set(sourceRows.map(row => String(extract(row, parsed))))].sort();
  const indices = new Map(domain.map((value, index) => [value, index]));
  return {
    indices: config.type === 'pie'
      ? data.map(point => indices.get(String(point.x)) ?? 0)
      : seriesKeys.map(key => indices.get(key) ?? 0),
    count: Math.max(1, domain.length),
  };
}

function monthOrder(month: 'long' | 'short') {
  const format = new Intl.DateTimeFormat(undefined, { month });
  return new Map(Array.from({ length: 12 }, (_, index) => [
    format.format(new Date(2000, index, 1)).toLowerCase(), index + 1,
  ] as const));
}

const MONTH_ORDER = monthOrder('long');
const SHORT_MONTH_ORDER = monthOrder('short');
const DOW_ORDER: Record<string, number> = {};
for (let d = 0; d < 7; d++) {
  const date = new Date(2000, 0, 2 + d); // Jan 2 2000 = Sunday
  const name = date.toLocaleString('default', { weekday: 'long' }).toLowerCase();
  DOW_ORDER[name] = d;
}

// Pivot and filter keys are strings. Keep padding private to their lexical sort.
export function dimSortKey(val: string, dim: string): string {
  if (!val) return '';
  const feature = getFeature(dim);
  if (isIntegerDateFeature(feature)) return val.padStart(4, '0');
  if (feature === 'month' || feature === 'monthshort') {
    const order = feature === 'monthshort' ? SHORT_MONTH_ORDER : MONTH_ORDER;
    const n = order.get(val.toLowerCase());
    return n !== undefined ? String(n).padStart(2, '0') : val.toLowerCase();
  }
  if (dim.endsWith(':dayofweek')) {
    const n = DOW_ORDER[val.toLowerCase()];
    return n !== undefined ? String(n) : val.toLowerCase();
  }
  return val.toLowerCase();
}

function makeExtractor(
  tableName: string,
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
  stripRefSuffix: boolean,
) {
  const featureCache = new Map<string, string | number>();
  const rowCache = new WeakMap<Row, Map<string, string | number>>();
  return (row: Row, expr: { col: string; feature: DateFeature | null }): string | number => {
    let perRow = rowCache.get(row);
    if (!perRow) { perRow = new Map(); rowCache.set(row, perRow); }
    const cacheKey = expr.feature ? `${expr.col}:${expr.feature}` : expr.col;
    const cached = perRow.get(cacheKey);
    if (cached !== undefined) return cached;
    const raw = resolveColumnPath(tableName, row, expr.col);
    let result: string | number;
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

const DEFAULT_LEGACY_MEDIAN_WINDOW = 7;

interface RateScale {
  size: number;
  unitSize: number;
  label: string;
}

function getRateScale(axis: RateXAxisKind, span?: ChartRateSpan): RateScale {
  const configuredSize = span?.size ?? 1;
  const size = Number.isFinite(configuredSize) && configuredSize > 0 ? configuredSize : 1;
  const timeUnit = axis === 'date'
    ? RATE_TIME_UNITS.find(unit => unit.value === span?.unit) ?? DEFAULT_RATE_TIME_UNIT
    : undefined;
  const unit = timeUnit?.value ?? 'X unit';
  return {
    size,
    unitSize: timeUnit?.milliseconds ?? 1,
    label: size === 1 ? unit : `${size.toLocaleString(undefined, { maximumSignificantDigits: 15 })} ${unit}s`,
  };
}

export function formatChartRateSpan(axis: RateXAxisKind, span?: ChartRateSpan): string {
  return getRateScale(axis, span).label;
}

export function getRateXAxisKind(xColumn: string, columns: ColumnPath[], groupBy?: string): RateXAxisKind | undefined {
  const { col, feature } = parseColumnExpression(xColumn);
  const type = columns.find(column => column.path === col)?.type;
  if (type === 'date' || type === 'datetime') {
    if (!feature || feature === 'year' || feature === 'yearmonth') return 'date';
    if ((feature === 'week' || feature === 'dayofyear' || feature === 'monthday') && groupBy) {
      const group = parseColumnExpression(groupBy);
      if (group.col === col && group.feature === 'year') return 'date';
    }
  } else if (!feature && (type === 'integer' || type === 'decimal' || type === 'calculated')) {
    return 'number';
  }
}

function rateXPosition(label: string | number, kind: RateXAxisKind, feature: DateFeature | null): number {
  if (!String(label).trim()) return NaN;
  if (kind === 'number' || feature === 'monthday') return Number(label);
  if (feature === 'week' || feature === 'dayofyear') {
    const ordinal = Number(label);
    const max = feature === 'week' ? 54 : 366;
    if (!Number.isInteger(ordinal) || ordinal < 1 || ordinal > max) return NaN;
    return ordinal * (feature === 'week' ? millisecondsInWeek : millisecondsInDay);
  }

  const iso = feature === 'year' ? `${label}-01-01` : String(label);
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
  { allRows, rateAxis, cumulative }: {
    allRows?: Row[]; // Full unfiltered rows determine the complete X domain.
    rateAxis?: RateXAxisKind;
    cumulative: boolean;
  },
): { data: ChartDatum[]; seriesKeys: string[]; positions: number[] } {
  const xExpr = parseColumnExpression(xCol);
  const groupExpr = groupBy ? parseColumnExpression(groupBy) : null;
  const extractValue = makeExtractor(tableName, resolveColumnPath, false);
  const domain = new Map<string | number, string | number>();
  const numericX = isIntegerDateFeature(xExpr.feature) || xExpr.feature === 'monthday';
  const getX = (row: Row) => {
    const label = extractValue(row, xExpr);
    if (numericX && typeof label !== 'number') return undefined;
    const key = rateAxis ? rateXPosition(label, rateAxis, xExpr.feature) : label;
    if (typeof key === 'number' && !Number.isFinite(key)) return undefined;
    if (!domain.has(key)) domain.set(key, label);
    return key;
  };
  for (const row of allRows ?? rows) getX(row);

  const ungroupedKey = yCol || 'value';
  const keys = new Set(groupExpr ? [] : [ungroupedKey]);
  const groups = new Map<string | number, Map<string, Aggregate>>();
  const strictNumbers = rateAxis && !cumulative;
  for (const row of rows) {
    const x = getX(row);
    if (x === undefined) continue;
    const raw = agg === 'count' ? '' : resolveColumnPath(tableName, row, yCol);
    const value = agg === 'count' ? 1 : strictNumbers ? Number(raw.trim() || NaN) : toNum(raw);
    if (rateAxis && !Number.isFinite(value)) continue;
    const series = groupExpr ? String(extractValue(row, groupExpr)) : ungroupedKey;
    keys.add(series);
    let bucket = groups.get(x);
    if (!bucket) {
      bucket = new Map();
      groups.set(x, bucket);
    }
    addValue(bucket, series, value, agg);
  }

  const xOrder = [...domain.entries()];
  if (rateAxis || numericX) xOrder.sort(([a], [b]) => Number(a) - Number(b));
  else if (xExpr.feature) xOrder.sort(([, a], [, b]) => dimSortKey(String(a), xCol).localeCompare(dimSortKey(String(b), xCol)));

  const seriesKeys = [...keys];
  const data = xOrder.map(([x, label]) => ({
    x: label,
    values: seriesKeys.map(series => {
      const group = groups.get(x)?.get(series);
      return (cumulative || rateAxis) && !group ? null : aggregateValue(group, agg);
    }),
  }));
  return { data, seriesKeys, positions: rateAxis ? xOrder.map(([x]) => Number(x)) : [] };
}

interface RateObservation { x: number; y: number }

const findPastWindowStart = bisector((point: RateObservation) => point.x).right;

function interpolateWindowStart(observations: RateObservation[], x: number): number | undefined {
  const after = findPastWindowStart(observations, x);
  if (!after) return undefined;
  const earlier = observations[after - 1];
  if (earlier.x === x) return earlier.y;
  const later = observations[after];
  if (!later) return undefined;
  const fraction = (x - earlier.x) / (later.x - earlier.x);
  return earlier.y + fraction * (later.y - earlier.y);
}

function applySeriesRates(data: ChartDatum[], positions: number[], index: number, scale: RateScale, window: number) {
  const history: RateObservation[] = [];
  let previous: RateObservation | undefined;
  for (let i = 0; i < data.length; i++) {
    const y = data[i].values[index];
    if (y === null || !Number.isFinite(y)) {
      data[i].values[index] = null;
      continue;
    }
    const x = positions[i];
    let fromY = previous?.y;
    let gap = previous ? x - previous.x : 0;
    if (window > 0) {
      history.push({ x, y });
      const start = x - window;
      // Wait for a full window, and interpolate when its start falls between observations.
      fromY = start < x ? interpolateWindowStart(history, start) : undefined;
      gap = window;
    } else {
      previous = { x, y };
    }

    const steps = gap / scale.unitSize / scale.size;
    const rate = fromY === undefined || !steps ? NaN : (y - fromY) / steps;
    data[i].values[index] = Number.isFinite(rate) ? rate : null;
  }
}

// Skip the leap-day slot when computing elapsed time and running totals for a common year.
function withoutLeapDay(data: ChartDatum[], positions: number[], series: number) {
  const leapDay = Date.UTC(MONTH_DAY_YEAR, 1, 29);
  const points: ChartDatum[] = [];
  const coordinates: number[] = [];
  data.forEach((point, i) => {
    if (point.x === leapDay) {
      point.values[series] = null;
      return;
    }
    points.push(point);
    if (positions.length) coordinates.push(positions[i] > leapDay ? positions[i] - millisecondsInDay : positions[i]);
  });
  return { data: points, positions: coordinates };
}

function getRateBucketSize(xColumn: string, columns: ColumnPath[]): number {
  const { col, feature } = parseColumnExpression(xColumn);
  if (feature === 'week') return millisecondsInWeek;
  if (feature === 'monthday' || feature === 'dayofyear' || (!feature && columns.some(column => column.path === col && column.type === 'date'))) {
    return millisecondsInDay;
  }
  return 0;
}

function applyRollingAverage(
  data: ChartDatum[], positions: number[], index: number, scale: RateScale,
  window: number, bucketSize: number, weightRecent: boolean,
) {
  const [first, last] = extent(data, (point, i) => point.values[index] !== null ? i : undefined);
  if (first === undefined || last === undefined) return;

  // Use the sum of the weights for daily/weekly buckets and the area under
  // the weight curve for events with no fixed bucket size.
  const bucketCount = bucketSize ? Math.ceil(window / bucketSize) : 0;
  const normalization = bucketSize
    ? bucketCount * bucketSize * (weightRecent ? 1 - ((bucketCount - 1) * bucketSize) / window / 2 : 1)
    : window * (weightRecent ? 0.5 : 1);
  const units = normalization / scale.unitSize / scale.size;
  const samples = data.slice(first, last + 1).map(point => point.values[index] ?? 0);
  let start = first;
  let activeSamples = 0;
  let total = 0;
  let weighted = 0;
  let previousX = positions[first];

  for (let i = first; i <= last; i++) {
    const x = positions[i];
    // As the window advances, every retained sample loses the same weight per unit of X.
    while (start < i && x - positions[start] >= window) {
      const sample = samples[start - first];
      if (sample !== 0) activeSamples--;
      total -= sample;
      if (weightRecent) weighted -= sample * (1 - (previousX - positions[start]) / window);
      start++;
    }
    const sample = samples[i - first];
    if (!activeSamples) {
      total = 0;
      weighted = 0;
    }
    if (weightRecent) weighted += sample - total * ((x - previousX) / window);
    total += sample;
    if (sample !== 0) activeSamples++;
    previousX = x;
    const rate = (weightRecent ? weighted : total) / units;
    data[i].values[index] = x - positions[first] >= window && Number.isFinite(rate) ? rate : null;
  }
}

function applyCenteredAverage(
  data: ChartDatum[], positions: number[], index: number, scale: RateScale, window: number, bucketSize: number,
) {
  const [first, last] = extent(data, (point, i) => point.values[index] !== null ? i : undefined);
  if (first === undefined || last === undefined) return;

  const halfWindow = window / 2;
  if (halfWindow <= 0) {
    for (let i = first; i <= last; i++) data[i].values[index] = null;
    return;
  }
  const unit = bucketSize || halfWindow;
  // Whole buckets on either side keep the peak aligned to an observed X value.
  const radius = bucketSize ? Math.floor((Math.ceil(window / bucketSize) - 1) / 2) : 1;
  const peak = bucketSize ? radius + 1 : 1;
  const normalization = bucketSize ? peak ** 2 : 1; // Sum of bucket weights or area under the triangle.
  const unitsPerOutput = scale.size * (scale.unitSize / unit);
  const coordinates = positions.slice(first, last + 1).map(position => {
    const coordinate = (position - positions[first]) / unit;
    return bucketSize ? Math.round(coordinate) : coordinate;
  });

  const sums = [0];
  const moments = [0];
  for (let offset = 0; offset < coordinates.length; offset++) {
    const sample = data[first + offset].values[index] ?? 0;
    sums.push(sums[offset] + sample);
    moments.push(moments[offset] + sample * coordinates[offset]);
  }

  let left = 0;
  let right = 0;
  const lastCoordinate = coordinates[coordinates.length - 1];
  for (let offset = 0; offset < coordinates.length; offset++) {
    const x = coordinates[offset];
    let rate: number | null = null;
    if (x >= radius && lastCoordinate - x >= radius) {
      while (coordinates[left] < x - radius) left++;
      while (right < coordinates.length && coordinates[right] <= x + radius) right++;
      // Sum the rising and falling linear weights using the totals and first moments.
      const middle = offset + 1;
      const older = (peak - x) * (sums[middle] - sums[left]) + (moments[middle] - moments[left]);
      const newer = (peak + x) * (sums[right] - sums[middle]) - (moments[right] - moments[middle]);
      const value = (older + newer) / normalization * unitsPerOutput;
      if (Number.isFinite(value)) rate = value;
    }
    data[first + offset].values[index] = rate;
  }
}

function fillCenteredBuckets(data: ChartDatum[], positions: number[], xColumn: string, bucketSize: number) {
  if (data.length < 2) return { data, positions };

  const { feature } = parseColumnExpression(xColumn);
  const first = positions[0];
  const span = positions[positions.length - 1] - first;
  // Keep every observation and cap the number of added points on long axes.
  const stride = bucketSize * Math.max(1, Math.ceil(span / bucketSize / 2000));
  const filledData: ChartDatum[] = [];
  const filledPositions: number[] = [];
  let next = first + stride;
  for (let i = 0; i < positions.length; i++) {
    const position = positions[i];
    while (next < position) {
      const label = feature === 'week' || feature === 'dayofyear' ? next / bucketSize
        : feature === 'monthday' ? next : new Date(next).toISOString().split('T')[0];
      filledData.push({ x: label, values: data[i].values.map(() => null) });
      filledPositions.push(next);
      next += stride;
    }
    if (next === position) next += stride;
    filledData.push(data[i]);
    filledPositions.push(position);
  }
  return { data: filledData, positions: filledPositions };
}

export function hasChartAxes(type: ChartConfig['type']): boolean {
  return type !== 'pie' && type !== 'table';
}

export function getChartRollingWindow(config: ChartConfig): ChartRateSmoothing | undefined {
  if (config.yTransform === 'median') {
    const size = config.medianWindow ?? DEFAULT_LEGACY_MEDIAN_WINDOW;
    return { size: Number.isSafeInteger(size) && size >= 3 ? size : DEFAULT_LEGACY_MEDIAN_WINDOW, unit: 'day' };
  }
  const window = config.yTransform === 'rolling' ? config.rollingWindow
    : config.yTransform === 'rate' ? config.rateSmoothing : undefined;
  if (!window || !Number.isFinite(window.size) || window.size <= 0) return undefined;
  return { ...window, weighting: window.weighting === 'recent' || window.weighting === 'centered' ? window.weighting : undefined };
}

export function getChartYTransform(config: ChartConfig): 'value' | 'cumulative' | 'rate' | 'rolling' {
  if (!hasChartAxes(config.type)) return 'value';
  if (config.yTransform === 'median') return 'rolling';
  if (config.yTransform === 'rate' && getChartRollingWindow(config)) return 'rolling';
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
  if (config.type === 'table' || !config.xColumn) return { data: [], seriesKeys: [] };
  const transform = getChartYTransform(config);
  const isRolling = transform === 'rolling';
  const needsRateAxis = isRolling || transform === 'rate';
  const columns = needsRateAxis ? getColumnPaths(config.table) : [];
  const rateAxis = needsRateAxis ? getRateXAxisKind(config.xColumn, columns, config.groupBy) : undefined;
  if (needsRateAxis && !rateAxis) return { data: [], seriesKeys: [] };
  const rateScale = rateAxis ? getRateScale(rateAxis, config.rateXStep) : undefined;
  const rateOfCumulative = !!rateAxis && config.rateSource === 'cumulative-sum';
  const smoothing = isRolling ? getChartRollingWindow(config) : undefined;
  const window = rateAxis && smoothing
    ? smoothing.size * getRateScale(rateAxis, smoothing).unitSize : 0;
  if (isRolling && (!(window > 0) || !Number.isFinite(window))) return { data: [], seriesKeys: [], rateUnit: rateScale?.label };
  // Older equal-weighted charts use an interpolated change across the window.
  const weightRecent = smoothing?.weighting === 'recent';
  const weightCentered = smoothing?.weighting === 'centered';
  const isLegacyMedian = config.yTransform === 'median';
  const useRollingTotals = isRolling && (config.yTransform === 'rolling' || isLegacyMedian || weightCentered || (rateOfCumulative && weightRecent));
  const cumulative = transform === 'cumulative' || rateOfCumulative;

  const { data, seriesKeys, positions } = aggregateData(
    rows, config.xColumn, config.yColumn, rateOfCumulative || useRollingTotals ? 'sum' : config.aggregate, config.groupBy,
    resolveColumnPath, config.table, { allRows, rateAxis, cumulative: !weightCentered && (cumulative || useRollingTotals) },
  );

  const bucketSize = useRollingTotals ? getRateBucketSize(config.xColumn, columns) : 0;
  const points = weightCentered && bucketSize ? fillCenteredBuckets(data, positions, config.xColumn, bucketSize) : { data, positions };
  const { col, feature } = parseColumnExpression(config.xColumn);
  const calendarByYear = feature === 'monthday' && config.groupBy === `${col}:year`;
  seriesKeys.forEach((key, series) => {
    const { data, positions } = calendarByYear && !isLeapYear(parseISO(`${key}-01-01`))
      ? withoutLeapDay(points.data, points.positions, series) : points;
    if (useRollingTotals && rateScale) {
      if (weightCentered) applyCenteredAverage(data, positions, series, rateScale, window, bucketSize);
      else applyRollingAverage(data, positions, series, rateScale, window, bucketSize, weightRecent);
      return;
    }
    if (cumulative) {
      const [first, last] = extent(data, (point, index) => point.values[series] !== null ? index : undefined);
      if (first === undefined || last === undefined) return;
      // cumsum treats missing buckets as zero, so it carries the total across interior gaps.
      const totals = cumsum(data, point => point.values[series]);
      for (let index = first; index <= last; index++) data[index].values[series] = totals[index];
    }
    if (rateScale) applySeriesRates(data, positions, series, rateScale, window);
  });

  return { data: points.data, seriesKeys, rateUnit: rateScale?.label };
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
  comparisons: Map<string, { previous: string; field: string }>;
}

const columnOrder = new Intl.Collator(undefined, { numeric: true });

export function showPivotTotalRow(config: ChartConfig) {
  return config.tableTotalRow ?? (config.tableTotalPosition !== 'none');
}

export function pivotPercentChange(previous: number | undefined, current: number | undefined) {
  if (previous === undefined || previous === 0 || current === undefined) return null;
  const change = (current - previous) / previous;
  return Number.isFinite(change) ? change : null;
}

export function buildPivotTable(
  rows: Row[],
  rowDims: string[],
  colDims: string[],
  yCol: string,
  agg: AggregateFunc,
  resolveColumnPath: (tableName: string, row: Row, path: string) => string,
  tableName: string,
  compareColumns = false,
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
    const rowVals = rowExprs.map(e => String(extractVal(row, e)));
    const colVals = colExprs.map(e => String(extractVal(row, e)));
    const rowJoined = rowVals.join('\0');
    const colJoined = colVals.join('\0');

    if (!rowKeyMap.has(rowJoined)) { rowKeyOrder.push(rowJoined); rowKeyMap.set(rowJoined, rowVals); }
    if (colExprs.length > 0 && !colKeyMap.has(colJoined)) { colKeyOrder.push(colJoined); colKeyMap.set(colJoined, colVals); }

    const raw = agg !== 'count' && yCol ? resolveColumnPath(tableName, row, yCol) : '';
    const value = agg === 'countDistinct' ? raw : agg === 'count' ? 1 : toNum(raw);
    const cellKey = `${rowJoined}\x01${colJoined}`;
    addValue(cellAggregates, cellKey, value, agg);
    addValue(rowAggregates, rowJoined, value, agg);
    if (colExprs.length > 0) addValue(colAggregates, colJoined, value, agg);
    // Distinct counts cannot be added across children. Aggregate each column
    // prefix directly, also retaining the outer group for period comparisons.
    const depth = agg === 'countDistinct' ? colVals.length - 1 : compareColumns && colVals.length > 1 ? 1 : 0;
    for (let length = 1; length <= depth; length++) {
      const prefix = colVals.slice(0, length).join('\0');
      addValue(cellAggregates, `${rowJoined}\x01${prefix}`, value, agg);
      addValue(colAggregates, prefix, value, agg);
    }
    addToAggregate(overall, value, agg);
  }

  const totals = (groups: Map<string, Aggregate>) =>
    new Map([...groups].map(([key, group]) => [key, aggregateValue(group, agg)]));
  const cells = totals(cellAggregates);
  const rowTotals = totals(rowAggregates);
  const colTotals = totals(colAggregates);
  const grandTotal = aggregateValue(overall, agg);
  const colKeys = colKeyOrder.map(k => colKeyMap.get(k)!);
  const comparisons: PivotResult['comparisons'] = new Map();
  if (compareColumns && colDims.length) {
    // Capture comparison order before the renderer applies display sorting.
    const sortKey = (key: string[]) => dimSortKey(key[0], colDims[0]);
    colKeys.sort((a, b) => columnOrder.compare(sortKey(a), sortKey(b)));
    const groups = new Set(colKeys.map(key => key[0]).filter(Boolean));
    for (const [previous, current] of pairs(groups)) {
      comparisons.set(current, { previous, field: `_change_${comparisons.size}` });
    }
  }

  // Derive display labels for dimension headers (strip :feature suffix for header)
  const dimLabel = (d: string) => d.includes(':') ? d.split(':')[0] : d;

  return {
    rowDims: rowDims.map(dimLabel),
    colDims: colDims.map(dimLabel),
    rowKeys: rowKeyOrder.map(k => rowKeyMap.get(k)!),
    colKeys,
    comparisons,
    cells,
    rowTotals,
    colTotals,
    grandTotal,
  };
}
