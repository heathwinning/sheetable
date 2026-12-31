import { fsum, max, mean, min } from 'd3-array';
import { applyChartFilters, getChartFilters } from './chartFilters';
import { applyChartValueFormat } from './chartFormat';
import type { MetricAggregate, ReportBlocks } from '../shared/reportTypes';
import type { ColumnDef, Row } from './types';
import type { UseAppStateReturn } from './useAppState';
import { getColumnDisplayFormat } from './columnDisplayFormat';

type NumberSource = Pick<UseAppStateReturn, 'resolveCalculatedValue'>;

export function reportNumber(state: NumberSource, table: string, column: ColumnDef) {
  return (row: Row) => {
    const value = column.type === 'calculated'
      ? state.resolveCalculatedValue(table, row, column.name)
      : row[column.name]?.trim() ? Number(row[column.name]) : undefined;
    return Number.isFinite(value) ? value : undefined;
  };
}

type Calculation = (rows: Row[], accessor: (row: Row) => number | undefined) => number | undefined;
const calculations: Record<Exclude<MetricAggregate, 'count'>, Calculation> = { sum: fsum, avg: mean, min, max };
const defaultFormat = new Intl.NumberFormat(undefined, { maximumSignificantDigits: 12 });

type MetricSource = NumberSource & Pick<UseAppStateReturn, 'getRows' | 'getColumnPaths' | 'resolveColumnPath'>;

export function metricValue(state: MetricSource, { table, aggregate, filtering, valueFormat }:
  Pick<ReportBlocks['Metric'], 'table' | 'aggregate' | 'filtering' | 'valueFormat'>, column?: ColumnDef) {
  const source = state.getRows(table);
  const rows = filtering?.filters?.length
    ? applyChartFilters(source, getChartFilters({ table, filters: filtering.filters }, state.getColumnPaths(table)),
      filtering.reportFilters ?? {}, state.resolveColumnPath, table)
    : source;
  const value = aggregate === 'count' ? rows.length
    : column && calculations[aggregate](rows, reportNumber(state, table, column));
  if (value === undefined || !Number.isFinite(value)) return '—';
  if (valueFormat) return applyChartValueFormat(value, { valueFormat });
  if (column && aggregate !== 'count') {
    const format = getColumnDisplayFormat(column.type, column.displayFormat);
    if (format) return format(String(value));
  }
  return defaultFormat.format(value);
}
