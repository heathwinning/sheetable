import { createContext, useContext, type Ref } from 'react';
import type { ReportColumnFormat, ReportTableOptions, ReportTableView } from '../shared/reportTypes';

export type ReportColumn<T> = {
  key: string;
  label: string;
  description?: string;
  format?: ReportColumnFormat;
  hasTotal?: boolean;
  percentage?: boolean;
  orderDependent?: boolean;
  display: (row: T) => string;
  number?: (row: T) => number | undefined;
};

const order = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

// Keep new columns in their generated order after the ones explicitly arranged.
export function reportTableColumns<T extends { key: string }>(columns: T[], view?: ReportTableView): T[] {
  if (!view?.columnOrder?.length) return columns;
  const rank = new Map(view.columnOrder.map((key, index) => [key, index]));
  return columns.toSorted((a, b) => (rank.get(a.key) ?? rank.size) - (rank.get(b.key) ?? rank.size));
}

export function reportTableRows<T>(rows: T[], columns: ReportColumn<T>[], view?: ReportTableView, rowLimit?: number) {
  const ordered = applyTableView(rows, columns, view);
  return rowLimit && rowLimit < ordered.length ? ordered.slice(0, rowLimit) : ordered;
}

function applyTableView<T>(rows: T[], columns: ReportColumn<T>[], view?: ReportTableView) {
  if (!view) return rows;
  let result = rows;
  for (const column of columns) {
    if (column.orderDependent) continue;
    const values = view.filters[column.key];
    if (!Array.isArray(values) || !values.length) continue;
    const selected = new Set(values);
    result = result.filter(row => selected.has(column.display(row)));
  }
  const sort = view.sort;
  const column = sort && columns.find(c => c.key === sort.key);
  if (!column || column.orderDependent || !sort) return result;
  const direction = sort.dir === 'asc' ? 1 : -1;
  return result.toSorted((a, b) => {
    if (!column.number) return direction * order.compare(column.display(a), column.display(b));
    const x = column.number(a), y = column.number(b);
    if (x == null || !Number.isFinite(x)) return y == null || !Number.isFinite(y) ? 0 : 1;
    if (y == null || !Number.isFinite(y)) return -1;
    return direction * (x - y);
  });
}

export const TableContext = createContext<ReportTableOptions & {
  update?: (view: ReportTableView) => void;
  enableControls?: Ref<HTMLDivElement>;
}>({});
export function useTableView(source: string) {
  const { view, ...controls } = useContext(TableContext);
  return { view: view?.source === source ? view : undefined, ...controls };
}
