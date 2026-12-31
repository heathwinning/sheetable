import { isReportPalette, type ReportPalette } from './reportPalettes';
import type { Data } from '@puckeditor/core';
import type { ReportGridProps } from './reportGrid';
import type { ReportDirection, ReportScale } from '../src/types';
import { decodeReportChart, isReportFilterSettings, type ReportFilterSettings, isReportDirection, isReportScale } from './reportChart';
import { isReportGridLayout, REPORT_GRID_CHILD_TYPES, REPORT_GRID_LIMIT, reportGridCell, reportGridCells } from './reportGrid';

export type SheetType = 'table' | 'chart' | 'view' | 'report';
export type SheetOrderEntry = { type: SheetType; name: string; hidden?: boolean };

export type ReportSummary = { id: string; name: string };
export type ReportRoot = { theme: string; accent: string; chartPalette?: ReportPalette; chartDirection?: ReportDirection; typography: string; spacing: string; footer: string };
export type GradientLimits = { lowerLimit?: number; midpoint?: number; upperLimit?: number };

export function validGradientLimits({ lowerLimit, midpoint = 0, upperLimit }: GradientLimits) {
  return Number.isFinite(midpoint)
    && (lowerLimit === undefined || (Number.isFinite(lowerLimit) && lowerLimit < midpoint))
    && (upperLimit === undefined || (Number.isFinite(upperLimit) && upperLimit > midpoint));
}

export type ReportColumnFormat =
  | { type: 'off' }
  | ({ type: 'scale'; low: string; high: string; midColor?: string; includeTotal?: boolean } & GradientLimits)
  | { type: 'fill'; color: string; includeTotal?: boolean };
export type ReportTableView = {
  columnOrder?: string[];
  columnLabels?: Record<string, string>;
  formats?: Record<string, ReportColumnFormat>;
  source: string;
  sort?: { key: string; dir: 'asc' | 'desc' };
  filters: Record<string, string[]>;
};
export type ReportTableOptions = { rowLimit?: number; showRowNumbers?: boolean; view?: ReportTableView };
export const metricAggregates = ['count', 'sum', 'avg', 'min', 'max'] as const;
export type MetricAggregate = typeof metricAggregates[number];

export type ReportBlocks = {
  Cover: { title: string; subtitle: string; label: string; logo: string; image: string; alt: string; layout: string; focus: string };
  Text: { heading: string; body: string; layout: string };
  Image: { image: string; alt: string; caption: string; size: string; focus: string };
  Callout: { body: string };
  Table: ReportTableOptions & { showTotalRow?: boolean; title: string; table: string; valueScale?: ReportScale; scaleColumn?: string };
  Chart: ReportTableOptions & { title: string; chart: string };
  Metric: { title: string; table: string; column: string; aggregate: MetricAggregate; filtering?: ReportFilterSettings; valueFormat?: string };
  Grid: ReportGridProps;
  PageBreak: Record<never, never>;
};
export type ReportData = Data<ReportBlocks, ReportRoot>;
export type ReportDefinition = { version: 1; data: ReportData };
export type ReportSheet = ReportSummary & { revision: number; definition: ReportDefinition };
export type ReportAssetPage = { images: string[]; cursor?: string };

const blockTypes = new Set(['Cover', 'Text', 'Image', 'Callout', 'Table', 'Chart', 'Metric', 'Grid', 'PageBreak']);
const gridChildTypes: ReadonlySet<string> = new Set(REPORT_GRID_CHILD_TYPES);

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function isColumnFormat(value: unknown): value is ReportColumnFormat {
  if (!isRecord(value) || (value.includeTotal !== undefined && typeof value.includeTotal !== 'boolean')) return false;
  const color = (input: unknown) => typeof input === 'string' && /^#[0-9a-f]{6}$/i.test(input);
  return value.type === 'off' || (value.type === 'fill' && color(value.color))
    || (value.type === 'scale' && color(value.low) && color(value.high)
      && validGradientLimits(value)
      && (value.midColor === undefined || color(value.midColor)));
}

function isReportProps(value: unknown): boolean {
  return isRecord(value) && Object.values(value).every(prop => typeof prop === 'string' && prop.length <= 20_000);
}

function hasContent(slot: unknown): boolean { return Array.isArray(slot) && slot.length > 0; }

function isBlock(block: unknown, ids: Set<string>, count: { value: number }, nested = false): boolean {
  if (++count.value > 150) return false;
  if (!isRecord(block) || typeof block.type !== 'string' || !blockTypes.has(block.type)
    || (nested && !gridChildTypes.has(block.type)) || !isRecord(block.props)) return false;
  const id = block.props.id;
  if (typeof id !== 'string' || !id || id.length > 120 || ids.has(id)) return false;
  ids.add(id);
  if (block.type === 'Metric') {
    const { filtering, ...props } = block.props;
    const { title, table, column, aggregate } = props;
    return (filtering === undefined || isReportFilterSettings(filtering))
      && isReportProps(props) && typeof title === 'string' && typeof table === 'string'
      && typeof column === 'string' && typeof aggregate === 'string'
      && (metricAggregates as readonly string[]).includes(aggregate);
  }
  if (block.type === 'Table' && block.props.valueScale !== undefined && !isReportScale(block.props.valueScale)) return false;
  if (block.type === 'Table' || block.type === 'Chart') {
    const { view, rowLimit, showRowNumbers, ...props } = block.props;
    if (showRowNumbers !== undefined && typeof showRowNumbers !== 'boolean') return false;
    if (rowLimit !== undefined && (typeof rowLimit !== 'number' || !Number.isSafeInteger(rowLimit) || rowLimit < 1)) return false;
    if (view !== undefined) {
      if (!isRecord(view) || typeof view.source !== 'string' || !isRecord(view.filters)
        || !Object.values(view.filters).every(values => Array.isArray(values) && values.every(v => typeof v === 'string'))) return false;
      if (view.columnOrder !== undefined && (!Array.isArray(view.columnOrder)
        || !view.columnOrder.every(key => typeof key === 'string')
        || new Set(view.columnOrder).size !== view.columnOrder.length)) return false;
      if (view.columnLabels !== undefined && (!isRecord(view.columnLabels)
        || !Object.values(view.columnLabels).every(label => typeof label === 'string' && label.trim()))) return false;
      if (view.formats !== undefined && (!isRecord(view.formats)
        || !Object.values(view.formats).every(isColumnFormat))) return false;
      const sort = view.sort;
      if (sort !== undefined && (!isRecord(sort) || typeof sort.key !== 'string'
        || (sort.dir !== 'asc' && sort.dir !== 'desc'))) return false;
    }
    if (block.type === 'Table') {
      const { showTotalRow, ...tableProps } = props;
      return (showTotalRow === undefined || typeof showTotalRow === 'boolean') && isReportProps(tableProps);
    }
    const { chart, ...otherProps } = props;
    if (!isReportProps(otherProps) || typeof chart !== 'string') return false;
    return chart.startsWith('{') ? chart.length <= 250_000 && !!decodeReportChart(chart) : chart.length <= 20_000;
  }
  if (block.type !== 'Grid') return isReportProps(block.props);
  const props = block.props;
  if (!isReportGridLayout(props.layout)) return false;
  for (const [key, prop] of Object.entries(props)) {
    if (key === 'id') continue;
    if (key === 'layout') continue;
    if (!(reportGridCells as readonly string[]).includes(key) || !Array.isArray(prop) || prop.length > 150) return false;
    for (const child of prop) if (!isBlock(child, ids, count, true)) return false;
  }
  const layout = props.layout;
  for (let row = 0; row < REPORT_GRID_LIMIT; row++) for (let column = 0; column < REPORT_GRID_LIMIT; column++) {
    const cell = reportGridCell(row, column);
    const active = row < layout.rows && column < layout.columns;
    const covered = layout.merges.some(m => (m.row !== row || m.column !== column)
      && row >= m.row && row < m.row + m.rowSpan && column >= m.column && column < m.column + m.columnSpan);
    if ((!active || covered) && hasContent(props[cell])) return false;
  }
  return true;
}

export function isReportDefinition(value: unknown): value is ReportDefinition {
  if (!isRecord(value) || value.version !== 1 || !isRecord(value.data)) return false;
  const { root, content } = value.data;
  if (!isRecord(root) || !isReportProps(root.props) || !Array.isArray(content) || content.length > 150) return false;
  if (isRecord(root.props) && root.props.chartPalette !== undefined && !isReportPalette(root.props.chartPalette)) return false;
  if (isRecord(root.props) && root.props.chartDirection !== undefined && !isReportDirection(root.props.chartDirection)) return false;
  if (value.data.zones !== undefined && (!isRecord(value.data.zones) || Object.keys(value.data.zones).length > 0)) return false;
  const ids = new Set<string>();
  const count = { value: 0 };
  if (!content.every(block => isBlock(block, ids, count))) return false;
  return JSON.stringify(value).length <= 250_000;
}

export function reportName(value: unknown) {
  if (typeof value !== 'string') return null;
  const name = value.trim();
  return name.length > 0 && name.length <= 100 ? name : null;
}
