import { parseISO } from 'date-fns/parseISO';
import { startOfDay } from 'date-fns/startOfDay';
import { applyDateFeature, formatColumnExpression, getFeature, isIntegerDateFeature, parseColumnExpression } from './columnExpressions';
import type { ColumnPath } from './columnExpressions';
import type { ChartConfig, ChartFilterConfig, Row } from './types';

export type ChartRangeKind = 'date' | 'number';
export interface ChartRange { from: string; through: string }
export type ChartFilterValue = { values: string[] } | ChartRange;
export type ChartFilterValues = Record<string, ChartFilterValue>;

type FilterInput = { type: 'multi' | 'single' } | { type: 'range'; kind: ChartRangeKind };
export type ChartFilter = FilterInput & {
  key: string;
  label: string;
  expression: string;
};

type ResolveColumnPath = (table: string, row: Row, path: string) => string;

export function getChartRangeKind(expression: string, columns: ColumnPath[]): ChartRangeKind | undefined {
  const { col, feature } = parseColumnExpression(expression);
  const type = columns.find(column => column.path === col)?.type;
  if (type === 'date' || type === 'datetime') {
    if (!feature || feature === 'yearmonth') return 'date';
    if (isIntegerDateFeature(feature)) return 'number';
  }
  if (!feature && (type === 'integer' || type === 'decimal' || type === 'calculated')) return 'number';
}

function filterKey(table: string, expression: string, input: FilterInput): string {
  return JSON.stringify([table, expression, input.type, input.type === 'range' ? input.kind : null]);
}

export function getSavedChartFilters(chart: Pick<ChartConfig, 'filters' | 'filterColumn'>): ChartFilterConfig[] {
  if (chart.filters?.some(filter => filter.column)) return chart.filters;
  return chart.filterColumn ? [{ column: chart.filterColumn }] : chart.filters ?? [];
}

export function getChartFilters(chart: Pick<ChartConfig, 'table' | 'filters' | 'filterColumn'>, columns: ColumnPath[]): ChartFilter[] {
  const filters = new Map<string, ChartFilter>();
  for (const { column: expression, type } of getSavedChartFilters(chart)) {
    if (!expression) continue;
    const kind = type === 'range' ? getChartRangeKind(expression, columns) : undefined;
    const input: FilterInput = kind ? { type: 'range', kind } : { type: type === 'single' ? 'single' : 'multi' };
    const key = filterKey(chart.table, expression, input);
    const fullLabel = formatColumnExpression(expression, columns);
    const label = fullLabel.split(' → ').at(-1) ?? fullLabel;
    filters.set(key, { ...input, key, expression, label });
  }
  return [...filters.values()];
}

export function validReportFilters(
  draft: Pick<ChartConfig, 'table' | 'filters' | 'filterColumn' | 'reportFilters'>,
  columns: ColumnPath[],
): boolean {
  if (!(draft.filters ?? []).every(filter => !!filter.column)) return false;
  return getChartFilters(draft, columns).every(filter => {
    const value = draft.reportFilters?.[filter.key];
    return filter.type !== 'range' || !value || 'values' in value || !!chartRangeBounds(value, filter.kind);
  });
}

export function getInitialChartFilterValues(charts: ChartConfig[]): Record<string, ChartFilterValues> {
  const initial: Record<string, ChartFilterValues> = {};
  for (const { id, table, filterColumn, filterValue } of charts) {
    if (filterColumn && filterValue) {
      // Older charts saved padded date parts such as day-of-year "009".
      const value = isIntegerDateFeature(getFeature(filterColumn)) ? filterValue.replace(/^0+(?=\d)/, '') : filterValue;
      initial[id] = { [filterKey(table, filterColumn, { type: 'multi' })]: { values: [value] } };
    }
  }
  return initial;
}

export function chartRangeBounds(range: ChartRange, kind: ChartRangeKind): [number, number] | null {
  const from = range.from ? rangePosition(range.from, kind) : -Infinity;
  const through = range.through ? rangePosition(range.through, kind) : Infinity;
  return from <= through ? [from, through] : null;
}

function rangePosition(value: string, kind: ChartRangeKind): number {
  if (!value) return NaN;
  return kind === 'number' ? Number(value) : startOfDay(parseISO(value)).getTime();
}

function filterValueReader(table: string, expression: string, resolve: ResolveColumnPath) {
  const { col, feature } = parseColumnExpression(expression);
  return (row: Row) => {
    const value = resolve(table, row, col);
    return String(feature ? applyDateFeature(value, feature) : value).trim();
  };
}

export function getChartFilterValues(rows: Row[], filter: ChartFilter, resolve: ResolveColumnPath, table: string): string[] {
  return [...new Set(rows.map(filterValueReader(table, filter.expression, resolve)).filter(Boolean))];
}

export function applyChartFilters(
  rows: Row[], filters: ChartFilter[], selections: ChartFilterValues, resolve: ResolveColumnPath, table: string,
): Row[] {
  let result = rows;
  for (const filter of filters) {
    const selection = selections[filter.key];
    if (!selection) continue;
    const read = filterValueReader(table, filter.expression, resolve);
    if (filter.type === 'range') {
      if ('values' in selection || (!selection.from && !selection.through)) continue;
      const bounds = chartRangeBounds(selection, filter.kind);
      if (!bounds) continue;
      const [from, through] = bounds;
      result = result.filter(row => {
        const value = rangePosition(read(row), filter.kind);
        return Number.isFinite(value) && value >= from && value <= through;
      });
    } else if ('values' in selection && selection.values.length) {
      const selected = filter.type === 'single' ? selection.values.slice(0, 1) : selection.values;
      const values = new Set(selected.map(value => value.toLowerCase()));
      result = result.filter(row => values.has(read(row).toLowerCase()));
    }
  }
  return result;
}
