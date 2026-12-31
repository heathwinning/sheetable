import { fsum, max, mean, min } from 'd3-array';
import type { MetricAggregate } from '../shared/reportTypes';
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

export function metricValue(state: NumberSource & Pick<UseAppStateReturn, 'getRows'>, table: string, aggregate: MetricAggregate, column?: ColumnDef) {
  const rows = state.getRows(table);
  if (aggregate === 'count') return defaultFormat.format(rows.length);
  if (!column) return '—';
  const value = calculations[aggregate](rows, reportNumber(state, table, column));
  if (value === undefined || !Number.isFinite(value)) return '—';
  return getColumnDisplayFormat(column.type, column.displayFormat)?.(String(value)) ?? defaultFormat.format(value);
}
