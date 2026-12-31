import { isReportPalette } from './reportPalettes';
import type { ChartConfig } from '../src/types';

const isRecord = (value: unknown): value is Record<string, unknown> =>
  value !== null && typeof value === 'object' && !Array.isArray(value);
const string = (value: unknown): value is string => typeof value === 'string';
const number = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value);
const boolean = (value: unknown): value is boolean => typeof value === 'boolean';
const oneOf = (...choices: string[]) => (value: unknown) => string(value) && choices.includes(value);
const paletteSpacing = (value: unknown) => value === 'consecutive' || value === 'spaced'
  || (number(value) && value >= 0 && value <= 100);
const paletteStep = (value: unknown) => Number.isSafeInteger(value) && typeof value === 'number' && value >= 1 && value <= 11;
export const isReportScale = oneOf('off', 'range', 'zero', 'range-reversed', 'zero-reversed');
export const isReportDirection = oneOf('normal', 'reverse');
const arrayOf = (check: (value: unknown) => boolean) => (value: unknown) => Array.isArray(value) && value.every(check);
const optional = (record: Record<string, unknown>, checks: Record<string, (value: unknown) => boolean>) =>
  Object.entries(checks).every(([key, check]) => record[key] === undefined || check(record[key]));
const span = (value: unknown) => isRecord(value) && number(value.size)
  && optional(value, { unit: oneOf('second', 'minute', 'hour', 'day', 'week') });
const smoothing = (value: unknown) => span(value) && isRecord(value)
  && optional(value, { weighting: oneOf('recent', 'centered') });
const filterValues = (value: unknown) => isRecord(value) && Object.values(value).every(selection =>
  isRecord(selection) && ('values' in selection
    ? arrayOf(string)(selection.values)
    : string(selection.from) && string(selection.through)));

export type ReportFilterSettings = Pick<ChartConfig, 'filters' | 'reportFilters'>;
const filterChecks = {
  filters: arrayOf(v => isRecord(v) && string(v.column) && optional(v, { type: oneOf('multi', 'single', 'range') })),
  reportFilters: filterValues,
};

export function isReportFilterSettings(value: unknown): value is ReportFilterSettings {
  return isRecord(value) && optional(value, filterChecks);
}

/** Embedded charts are stored in the existing Chart.chart string property. */
export function encodeReportChart(config: ChartConfig): string {
  return JSON.stringify(config);
}

/** Legacy workbook chart links are JSON arrays and are deliberately left to the caller. */
export function decodeReportChart(value: string): ChartConfig | undefined {
  if (!value.startsWith('{')) return undefined;
  let chart: unknown;
  try { chart = JSON.parse(value); } catch { return undefined; }
  if (!isRecord(chart)
    || !['id', 'title', 'table', 'xColumn', 'yColumn'].every(key => string(chart[key]))
    || !oneOf('bar', 'line', 'area', 'pie', 'scatter', 'table')(chart.type)
    || !(chart.type === 'table' && chart.aggregate === 'countDistinct' && chart.yColumn
      || oneOf('sum', 'count', 'avg', 'min', 'max', 'none')(chart.aggregate))) return undefined;
  const valid = optional(chart, {
    groupBy: string, legendOrder: oneOf('plot', 'reverse', 'desc'), showPieValue: boolean, showPiePercentage: boolean,
    yTransform: oneOf('cumulative', 'rate', 'rolling', 'median'),
    rateXStep: span, rollingWindow: smoothing, medianWindow: number, rateSmoothing: smoothing,
    rateSource: oneOf('cumulative-sum'), cumulativeY: boolean, xLabel: string, yLabel: string,
    tableRows: arrayOf(string), tableColumns: arrayOf(string), tableTotalPosition: oneOf('start', 'end', 'none'),
    tableTotalRow: boolean, tablePercentChange: boolean, tableCumulativePercent: boolean,
    tableSort: v => isRecord(v) && string(v.key) && oneOf('asc', 'desc')(v.dir),
    rowOrder: oneOf('natural', 'label-asc', 'label-desc', 'value-asc', 'value-desc'),
    colOrder: oneOf('natural', 'label-asc', 'label-desc', 'value-asc', 'value-desc'),
    tableRowDimSort: arrayOf(oneOf('asc', 'desc', 'none')), tableColDimSort: arrayOf(oneOf('asc', 'desc', 'none')),
    valueCalc: string, valueFormat: string,
    yModifier: v => isRecord(v) && optional(v, { multiplier: number, divisor: number, thousands: boolean,
      decimals: number, prefix: string, suffix: string }),
    stacked: boolean, filterColumn: string,
    filterOperator: oneOf('eq', 'neq', 'gt', 'gte', 'lt', 'lte', 'contains', 'is_empty', 'is_not_empty'),
    filterValue: string,
    ...filterChecks,
    reportPalette: isReportPalette, reportDirection: isReportDirection,
    reportPaletteStep: paletteStep,
    reportPaletteSpacing: paletteSpacing,
    reportValueScale: isReportScale, reportPercentScale: isReportScale, reportScaleTotals: boolean,
  });
  return valid ? chart as unknown as ChartConfig : undefined;
}
