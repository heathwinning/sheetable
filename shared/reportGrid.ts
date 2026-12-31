import type { Slot } from '@puckeditor/core';
import type { ReportBlocks } from './reportTypes';

export const REPORT_GRID_LIMIT = 6;
export const REPORT_GRID_CHILD_TYPES = ['Text', 'Image', 'Callout', 'Table', 'Chart', 'Metric'] as const;
export type ReportGridCell = `cell_${number}_${number}`;
export type ReportGridMerge = { row: number; column: number; rowSpan: number; columnSpan: number };
export type ReportGridLayout = { rows: number; columns: number; gap: number; merges: ReportGridMerge[] };

export function reportGridCell(row: number, column: number): ReportGridCell {
  return `cell_${row}_${column}`;
}

export const reportGridCells: ReportGridCell[] = Array.from(
  { length: REPORT_GRID_LIMIT * REPORT_GRID_LIMIT },
  (_, index) => reportGridCell(Math.floor(index / REPORT_GRID_LIMIT), index % REPORT_GRID_LIMIT),
);

export type ReportGridProps = { layout: ReportGridLayout } & Record<ReportGridCell, Slot<ReportBlocks>>;

export function isReportGridLayout(value: unknown): value is ReportGridLayout {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const layout = value as Record<string, unknown>;
  if (!Number.isInteger(layout.rows) || (layout.rows as number) < 1 || (layout.rows as number) > REPORT_GRID_LIMIT
    || !Number.isInteger(layout.columns) || (layout.columns as number) < 1 || (layout.columns as number) > REPORT_GRID_LIMIT
    || !Number.isInteger(layout.gap) || (layout.gap as number) < 0 || (layout.gap as number) > 32
    || !Array.isArray(layout.merges)) return false;
  const occupied = new Set<string>();
  for (const value of layout.merges) {
    if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
    const merge = value as Record<string, unknown>;
    const { row, column, rowSpan, columnSpan } = merge;
    if (![row, column, rowSpan, columnSpan].every(Number.isInteger)
      || (row as number) < 0 || (column as number) < 0 || (rowSpan as number) < 1 || (columnSpan as number) < 1
      || (row as number) + (rowSpan as number) > (layout.rows as number)
      || (column as number) + (columnSpan as number) > (layout.columns as number)
      || (rowSpan as number) * (columnSpan as number) < 2) return false;
    for (let r = row as number; r < (row as number) + (rowSpan as number); r++) {
      for (let c = column as number; c < (column as number) + (columnSpan as number); c++) {
        const key = `${r}:${c}`;
        if (occupied.has(key)) return false;
        occupied.add(key);
      }
    }
  }
  return true;
}
