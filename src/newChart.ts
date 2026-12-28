import type { ChartConfig } from './types';
import type { UseAppStateReturn } from './useAppState';

export function newChart(state: Pick<UseAppStateReturn, 'tableIds' | 'getSchema'>): ChartConfig {
  const table = state.tableIds[0] ?? '';
  const columns = state.getSchema(table)?.columns ?? [];
  return {
    id: crypto.randomUUID(),
    title: 'New Chart',
    type: 'bar',
    table,
    xColumn: columns[0]?.name ?? '',
    yColumn: columns.find(c => c.type === 'integer' || c.type === 'decimal')?.name ?? '',
    aggregate: 'sum',
    tableRows: [],
    tableColumns: [],
  };
}
