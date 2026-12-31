import React, { useState, useCallback, useEffect, useRef, useMemo } from 'react';
import { cumsum, group } from 'd3-array';
import tinycolor from 'tinycolor2';
import { interpolateRgb } from 'd3-interpolate';
import { utcTicks } from 'd3-time';
import { parseISO } from 'date-fns/parseISO';
import { useSheetRows } from './useSheetRows';
import { useParams, useSearchParams } from 'react-router-dom';
import GridLayout, { WidthProvider } from 'react-grid-layout/legacy';
import 'react-grid-layout/css/styles.css';
import 'react-resizable/css/styles.css';
import {
  BarChart, Bar, LineChart, Line, AreaChart, Area, PieChart, Pie, Label, type PieLabelRenderProps,
  ScatterChart, Scatter, XAxis, YAxis, CartesianGrid, Tooltip, Legend, type LegendPayload,
  ResponsiveContainer, useChartWidth, useChartHeight,
} from 'recharts';
import { AgGridReact } from 'ag-grid-react';
import { AllCommunityModule, themeQuartz } from 'ag-grid-community';
import type { ColDef, ColGroupDef, CellStyle } from 'ag-grid-community';
import { sharedDefaultColDef } from './gridDefaults';
import { SelectionSumBar } from './SelectionSumBar';
import type { SelectionStats } from './SelectionSumBar';
import type { UseAppStateReturn } from './useAppState';
import type { ChartConfig, ChartLayoutItem, Row } from './types';
import { applyChartValueFormat } from './chartFormat';
import { showPivotTotalRow, buildPivotTable, buildPlotData, splitPieData, pivotPercentChange, dimSortKey, getChartRollingWindow, getChartYTransform, getReportColorIndices, type ChartDatum } from './chartData';
import { newChart } from './newChart';
import { ChartConfigModal } from './ChartConfigModal';
import { ReportColumnOrder, ReportHeader } from './ReportTableControls';
import { reportTableColumns, reportTableRows, useTableView, type ReportColumn } from './reportTableView';
import { ChartFilterControl } from './ChartFilterControl';
import { applyChartFilters, getChartFilters, getChartFilterValues, getInitialChartFilterValues } from './chartFilters';
import type { ChartFilter, ChartFilterValues } from './chartFilters';
import { ChartDirection, ChartPalette } from './reportChartTheme';
import { getReportChartColors, columnFormat, columnStyle } from './reportChartColors';
import { DATE_FEATURES, formatMonthDay, getFeature, isIntegerDateFeature, stripFeature } from './columnExpressions';

const RGL = WidthProvider(GridLayout);
const CHART_COLORS = ['#6366f1', '#22d3ee', '#f59e0b', '#10b981', '#ef4444', '#8b5cf6', '#f97316', '#06b6d4'];

const MONTH_YEAR_FORMAT = new Intl.DateTimeFormat(undefined, { month: 'short', year: 'numeric' });
const RATE_FORMAT = new Intl.NumberFormat(undefined, { maximumSignificantDigits: 6 });

// Format a numeric value using chartFormat (calc + template), falling back to legacy ColumnModifier
function formatValue(n: number, config: Pick<ChartConfig, 'valueCalc' | 'valueFormat' | 'yModifier'>): string {
  return applyChartValueFormat(n, config);
}

// Display calendar labels without changing the keys used for grouping and sorting.
function fmtDimVal(val: string, dim: string): string {
  if (dim.endsWith(':monthday') && val) return formatMonthDay(val);
  if (dim.endsWith(':yearmonth')) {
    const d = parseISO(val);
    if (!isNaN(d.getTime())) return MONTH_YEAR_FORMAT.format(d);
  }
  return val || '—';
}

// ── Chart renderer ───────────────────────────────────────────────────────────

const percentOptions = { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 1 } as const;
const percentFormat = new Intl.NumberFormat(undefined, percentOptions);
const changeFormat = new Intl.NumberFormat(undefined, { ...percentOptions, signDisplay: 'exceptZero' });

function formatPercent(value: unknown, change: boolean) {
  return typeof value === 'number' ? (change ? changeFormat : percentFormat).format(value) : '—';
}

// ── Pivot Table Grid ──────────────────────────────────────────────────────────

type PivotRow = Record<string, unknown>;
type PivotProps = {
  config: ChartConfig;
  colDefs: (ColDef | ColGroupDef)[];
  rowData: PivotRow[];
  totalRow?: PivotRow;
  cumulative: Map<string, string>;
};

// Always run after the view has selected and ordered its rows. The footer
// summarizes the result and never contributes a second copy of the values.
function updateCumulative(rows: PivotRow[], cumulative: Map<string, string>, footer?: PivotRow) {
  for (const [field, source] of cumulative) {
    const running = cumsum(rows, row => Number(row[source] ?? 0));
    const total = running[running.length - 1];
    running.forEach((sum, i) => {
      const share = sum / total;
      rows[i][field] = Number.isFinite(share) ? share : null;
    });
    if (footer) footer[field] = total && Number.isFinite(total) ? 1 : null;
  }
}

const PivotTableGrid: React.FC<PivotProps> = ({ colDefs, rowData, totalRow, cumulative }) => {
  const [pivotCellStats, setPivotCellStats] = useState<SelectionStats | null>(null);
  const pivotGridRef = useRef<AgGridReact>(null);
  const wrapperRef = useRef<HTMLDivElement>(null);
  const selectionRef = useRef<{ minRow: number; maxRow: number; minColIdx: number; maxColIdx: number } | null>(null);
  const colOrderRef = useRef<string[]>([]);

  const pivotGridTheme = themeQuartz.withParams({
    backgroundColor: 'var(--color-surface)',
    foregroundColor: 'var(--color-text)',
    headerBackgroundColor: 'var(--color-surface-2)',
    borderColor: 'var(--color-border)',
    rowHoverColor: 'var(--color-cell-editing)',
    columnBorder: true,
    cellHorizontalPaddingScale: 0.5,
    headerFontSize: 11,
    fontSize: 12,
    rowHeight: 24,
    headerHeight: 26,
  });

  const defaultColDef = useMemo(() => ({
    ...sharedDefaultColDef,
    resizable: true,
    suppressMovable: true,
    cellClassRules: {
      'cell-selected': (params: { node: { rowIndex: number | null; rowPinned?: string | null }; column: { getColId: () => string } }) => {
        if (!selectionRef.current) return false;
        const sel = selectionRef.current;
        const colIdx = colOrderRef.current.indexOf(params.column.getColId());
        if (colIdx < sel.minColIdx || colIdx > sel.maxColIdx) return false;
        // Pinned bottom row (total) is treated as rowIndex -1
        if (params.node.rowPinned === 'bottom') return sel.minRow <= -1;
        const rowIndex = params.node.rowIndex;
        if (rowIndex === null) return false;
        return rowIndex >= Math.max(0, sel.minRow) && rowIndex <= sel.maxRow;
      },
    },
  }), []); // stable — reads refs only

  const applyPivotSelection = useCallback((
    anchor: { rowIndex: number; colId: string },
    active: { rowIndex: number; colId: string },
  ) => {
    const api = pivotGridRef.current?.api;
    if (!api) return;
    const colIds = colOrderRef.current;
    const anchorColIdx = colIds.indexOf(anchor.colId);
    const activeColIdx = colIds.indexOf(active.colId);
    if (anchorColIdx < 0 || activeColIdx < 0) return;
    selectionRef.current = {
      minRow: Math.min(anchor.rowIndex, active.rowIndex),
      maxRow: Math.max(anchor.rowIndex, active.rowIndex),
      minColIdx: Math.min(anchorColIdx, activeColIdx),
      maxColIdx: Math.max(anchorColIdx, activeColIdx),
    };
    api.refreshCells({ force: true });
    const sel = selectionRef.current;
    const nums: number[] = [];
    // Include pinned bottom (total) row if selection covers rowIndex -1
    if (sel.minRow <= -1) {
      const pinnedRow = api.getPinnedBottomRow(0);
      if (pinnedRow) {
        for (let ci = sel.minColIdx; ci <= sel.maxColIdx; ci++) {
          const cid = colIds[ci];
          if (!cid) continue;
          const raw = api.getCellValue({ rowNode: pinnedRow, colKey: cid });
          if (raw === null || raw === undefined || raw === '') continue;
          const n = Number(raw);
          if (!isNaN(n)) nums.push(n);
        }
      }
    }
    for (let r = Math.max(0, sel.minRow); r <= sel.maxRow; r++) {
      const rowNode = api.getDisplayedRowAtIndex(r);
      if (!rowNode) continue;
      for (let ci = sel.minColIdx; ci <= sel.maxColIdx; ci++) {
        const cid = colIds[ci];
        if (!cid) continue;
        const raw = api.getCellValue({ rowNode, colKey: cid });
        if (raw === null || raw === undefined || raw === '') continue;
        const n = Number(raw);
        if (!isNaN(n)) nums.push(n);
      }
    }
    if (nums.length === 0) {
      setPivotCellStats(null);
    } else {
      const sum = nums.reduce((a, b) => a + b, 0);
      setPivotCellStats({ sum, count: nums.length, avg: sum / nums.length });
    }
  }, []);

  useEffect(() => {
    const el = wrapperRef.current;
    if (!el) return;

    let anchorCell: { rowIndex: number; colId: string } | null = null;
    let downX = 0;
    let downY = 0;

    const getCellAt = (x: number, y: number) => {
      let node = document.elementFromPoint(x, y) as HTMLElement | null;
      while (node && !node.classList.contains('ag-cell')) node = node.parentElement;
      if (!node) return null;
      const colId = node.getAttribute('col-id');
      let row = node.parentElement;
      while (row && !row.classList.contains('ag-row')) row = row.parentElement;
      if (!row || !colId) return null;
      // Pinned bottom row (total) → treat as rowIndex -1
      if (row.classList.contains('ag-row-pinned')) {
        const attr = row.getAttribute('row-index') ?? '';
        if (attr.startsWith('b-')) return { rowIndex: -1, colId };
        return null; // skip top-pinned
      }
      const rowIndex = parseInt(row.getAttribute('row-index') ?? '', 10);
      if (isNaN(rowIndex) || rowIndex < 0) return null;
      return { rowIndex, colId };
    };

    const isCellInSelection = (cell: { rowIndex: number; colId: string }): boolean => {
      if (!selectionRef.current) return false;
      const sel = selectionRef.current;
      const colIdx = colOrderRef.current.indexOf(cell.colId);
      return (
        cell.rowIndex >= sel.minRow && cell.rowIndex <= sel.maxRow &&
        colIdx >= sel.minColIdx && colIdx <= sel.maxColIdx
      );
    };

    const onPointerDown = (e: PointerEvent) => {
      if (!e.isPrimary) return;
      downX = e.clientX;
      downY = e.clientY;
    };
    const onPointerUp = (e: PointerEvent) => {
      if (!e.isPrimary) return;
      if (Math.hypot(e.clientX - downX, e.clientY - downY) > 8) return;
      const cell = getCellAt(e.clientX, e.clientY);
      if (!cell) {
        anchorCell = null;
        selectionRef.current = null;
        pivotGridRef.current?.api?.refreshCells({ force: true });
        setPivotCellStats(null);
        return;
      }
      if (!anchorCell) {
        anchorCell = cell;
        applyPivotSelection(cell, cell);
      } else if (isCellInSelection(cell)) {
        anchorCell = null;
        selectionRef.current = null;
        pivotGridRef.current?.api?.refreshCells({ force: true });
        setPivotCellStats(null);
      } else {
        applyPivotSelection(anchorCell, cell);
      }
    };

    el.addEventListener('pointerdown', onPointerDown);
    el.addEventListener('pointerup', onPointerUp);
    return () => {
      el.removeEventListener('pointerdown', onPointerDown);
      el.removeEventListener('pointerup', onPointerUp);
    };
  }, [applyPivotSelection]);

  return (
    <div style={{ height: '100%', position: 'relative' }} ref={wrapperRef}>
      <AgGridReact
        ref={pivotGridRef}
        theme={pivotGridTheme}
        modules={[AllCommunityModule]}
        rowData={rowData}
        columnDefs={colDefs}
        pinnedBottomRowData={totalRow ? [totalRow] : []}
        defaultColDef={defaultColDef}
        getRowStyle={params => params.node.rowPinned === 'bottom' ? { background: 'var(--color-surface-2)', fontWeight: 600 } : undefined}
        postSortRows={cumulative.size ? ({ nodes }) => {
          updateCumulative(nodes.map(node => node.data!), cumulative, totalRow);
        } : undefined}
        onModelUpdated={cumulative.size ? ({ api }) => {
          api.refreshCells({ columns: [...cumulative.keys()] });
        } : undefined}
        suppressColumnVirtualisation
        onFirstDataRendered={e => {
          e.api.autoSizeAllColumns();
          const cols = e.api.getColumns();
          colOrderRef.current = cols ? cols.map(c => c.getColId()) : [];
        }}
        onDisplayedColumnsChanged={e => {
          const cols = e.api.getColumns();
          colOrderRef.current = cols ? cols.map(c => c.getColId()) : [];
        }}
      />
      <SelectionSumBar stats={pivotCellStats} placement="above" />
    </div>
  );
};

function ReportPivotTable({ config, colDefs, rowData, totalRow, cumulative }: PivotProps) {
  const source = JSON.stringify([config.id, config.table, config.tableRows, config.tableColumns]);
  const { view, rowLimit, showRowNumbers } = useTableView(source);
  type Column = ReportColumn<Record<string, unknown>>;
  const headers: { label?: string; colSpan: number; column?: Column }[][] = [];
  const generated: (Column & { field: string; numeric: boolean; groups: ColGroupDef[] })[] = [];

  function collect(column: ColDef | ColGroupDef, groups: ColGroupDef[]) {
    if ('children' in column) {
      column.children.forEach(child => collect(child, [...groups, column]));
      return;
    }
    if (!column.field) return;
    const path = groups.map(group => group.headerName ?? '');
    const field = column.field;
    const label = column.headerName ?? '';
    const numeric = column.type === 'numericColumn';
    const keyPath = [...path, ...(column.context?.reportHeaderPath ?? [label])];
    const fieldType = numeric ? field.replace(/_\d+$/, '') : field;
    let key = JSON.stringify([fieldType, ...keyPath]);
    // A flat value column is the same column with or without neighbouring percentages.
    // Preserve the older grouped key if it already carries a sort, filter, format, label or custom order.
    if (fieldType === '_col' && !path.length) {
      const grouped = JSON.stringify([fieldType, label, 'Total']);
      key = view?.sort?.key === grouped || view?.filters[grouped] || view?.formats?.[grouped]
        || view?.columnLabels?.[grouped] || view?.columnOrder?.includes(grouped)
        ? grouped : JSON.stringify([fieldType, label]);
    }
    const isTotal = fieldType === '_total' || fieldType === '_subtotal';
    const percentage = fieldType === '_change' || fieldType === '_cumulative';
    const legacy = numeric && (!isTotal || config.reportScaleTotals)
      ? percentage ? config.reportPercentScale : config.reportValueScale
      : undefined;
    const header: Column = {
      key, label, description: percentage ? keyPath.join(' · ') : [...path, label].join(' · '),
      orderDependent: cumulative.has(field), percentage, hasTotal: !!totalRow,
      format: columnFormat(view, key, legacy, config.reportScaleTotals),
      display: row => percentage ? formatPercent(row[field], fieldType === '_change')
        : typeof row[field] === 'number' ? formatValue(row[field], config) : String(row[field] ?? ''),
      number: numeric ? row => typeof row[field] === 'number' ? row[field] : undefined : undefined,
    };
    generated.push({ ...header, field, numeric, groups });
  }

  colDefs.forEach(column => collect(column, []));
  const columns = reportTableColumns(generated, view);
  // A custom order can split a group. Repeat its heading for each contiguous run.
  columns.forEach((column, index) => {
    column.groups.forEach((group, depth) => {
      const row = headers[depth] ??= [];
      if (columns[index - 1]?.groups[depth] === group) row[row.length - 1].colSpan++;
      else row.push({ label: group.headerName, colSpan: 1 });
    });
    const row = headers[column.groups.length] ??= [];
    const showPeriod = view?.columnOrder?.length && column.percentage && !column.groups.length;
    row.push({ colSpan: 1, column: showPeriod && column.description ? { ...column, label: column.description } : column });
  });
  const ordered = reportTableRows(rowData, columns, view, rowLimit);
  const visible = cumulative.size ? ordered.map(row => ({ ...row })) : ordered;
  const footer = totalRow && { ...totalRow };
  if (footer && visible.length !== rowData.length) footer._dim_0 = 'Total (all)';
  updateCumulative(visible, cumulative, footer);
  const rows = footer ? [...visible, footer] : visible;
  const cells = columns.map(column => ({ ...column, style: columnStyle(visible, column, footer) }));

  return <ReportColumnOrder source={source} columns={columns}>
    <table>
      <thead>
        {headers.map((row, depth) => (
          <tr key={depth}>
            {showRowNumbers && depth === 0 && <th className="report-row-number" scope="col" aria-label="Row number" rowSpan={headers.length}>#</th>}
            {row.map(({ label, colSpan, column }, index) => column
              ? <ReportHeader key={column.key} column={column} rows={rowData} source={source} rowSpan={headers.length - depth} />
              : <th key={index} colSpan={colSpan}>{label}</th>)}
          </tr>
        ))}
      </thead>
      <tbody>
        {rows.map((row, index) => (
          <tr key={index} className={index === visible.length ? 'report-pivot-total' : undefined}>
            {showRowNumbers && <td className="report-row-number">{index < visible.length ? index + 1 : null}</td>}
            {cells.map(({ field, numeric, display, style }) => {
              if (field === '_dim_0') return <th key={field} scope="row" style={style(row)}>{display(row)}</th>;
              return <td key={field} className={numeric ? 'report-pivot-value' : undefined} style={style(row)}>
                {display(row)}
              </td>;
            })}
          </tr>
        ))}
      </tbody>
    </table>
  </ReportColumnOrder>;
}

// ── Chart Renderer ────────────────────────────────────────────────────────────

interface PieKey {
  name: string;
  fill: string;
}

function SplitPieLegend({ categories, segments, order }: {
  categories: PieKey[];
  segments: (PieKey & { parent: number; subcategory: string })[];
  order: ChartConfig['legendOrder'];
}) {
  const width = useChartWidth() ?? 0;
  const height = useChartHeight() ?? 0;
  const side = width >= 380 && width >= height * 1.15;
  const children = group(segments, segment => segment.parent);
  function ordered<T>(items: T[], label: (item: T) => string) {
    if (order === 'plot') return items;
    if (order === 'reverse') return items.toReversed();
    return items.toSorted((a, b) => label(a).localeCompare(label(b)) * (order === 'desc' ? -1 : 1));
  }
  const parents = ordered([...children.keys()], index => categories[index].name);
  const entry = (color: string, label: string) => (
    <div className="pie-key-entry"><span style={{ backgroundColor: color }} />{label}</div>
  );
  return <Legend
    layout={side ? 'vertical' : 'horizontal'}
    align={side ? 'right' : 'center'}
    verticalAlign={side ? 'middle' : 'bottom'}
    wrapperStyle={side ? { maxWidth: '38%' } : undefined}
    content={() => <div className={side ? 'pie-key' : 'pie-key pie-key-bottom'} style={{ maxHeight: side ? height : height * 0.35, flexDirection: side ? 'column' : 'row' }}>
      {parents.map(index => (
        <div key={index} className="pie-key-group">
          {entry(categories[index].fill, categories[index].name)}
          {ordered(children.get(index)!, item => item.subcategory).map(segment => (
            <div key={segment.subcategory}>{entry(segment.fill, segment.subcategory)}</div>
          ))}
        </div>
      ))}
    </div>}
  />;
}

function ChartLegend({ labels, order, report }: {
  labels: string[];
  order: ChartConfig['legendOrder'];
  report?: boolean;
}) {
  const width = useChartWidth() ?? 0;
  const height = useChartHeight() ?? 0;
  // Recharts sorts by label by default. Rank the displayed labels explicitly
  // for plot order, since legend payload registration can change on rerender.
  const itemSorter = useMemo(() => {
    if (!order) return 'value' as const;
    const sorted = order === 'desc' ? labels.toSorted() : labels;
    const ranks = new Map(sorted.map((label, index) => [label, order === 'plot' ? index : -index]));
    return (item: LegendPayload) => ranks.get(item.value ?? '') ?? 0;
  }, [labels, order]);
  if (!report) return <Legend itemSorter={itemSorter} />;
  const side = width >= 360 && labels.length * 30 <= height;
  return <Legend
    itemSorter={itemSorter}
    layout={side ? 'vertical' : 'horizontal'}
    align={side ? 'right' : 'center'}
    verticalAlign={side ? 'middle' : 'bottom'}
    iconType="rect"
    iconSize={22}
    labelStyle={{ color: 'var(--report-ink)', fontWeight: 600, verticalAlign: 'middle' }}
    wrapperStyle={side ? { maxWidth: '32%', paddingLeft: 12, lineHeight: '30px', overflowWrap: 'anywhere' } : undefined}
  />;
}

const ChartRendererInner: React.FC<{
  config: ChartConfig;
  data: ChartDatum[];
  seriesKeys: string[];
  reportColors?: ReturnType<typeof getReportColorIndices>;
  rateUnit?: string;
  rows?: Row[];
  resolveColumnPath?: (tableName: string, row: Row, path: string) => string;
  getColumnPaths?: (tableId: string) => { path: string; label: string; type?: string }[];
  onSortChange?: (sort: { key: string; dir: 'asc' | 'desc' } | undefined) => void;
  revision?: number;
  report?: boolean;
}> = ({ config, data, seriesKeys, reportColors, rateUnit, rows, resolveColumnPath, getColumnPaths, report }) => {
  const chartPalette = React.useContext(ChartPalette);
  const chartDirection = React.useContext(ChartDirection);
  const colors = report
    ? getReportChartColors(config.reportPalette ?? chartPalette, reportColors?.count ?? 1,
      (config.reportDirection ?? chartDirection) === 'reverse')
    : CHART_COLORS;
  const colorAt = (index: number) => colors[(report ? reportColors?.indices[index] ?? index : index) % colors.length];
  const stackedReport = report && seriesKeys.length > 1;
  const outline = report ? { stroke: 'var(--report-ink)', strokeOpacity: 0.35, strokeWidth: 0.8 } : {};
  if (config.type === 'table') {
    const rowDims = config.tableRows?.length ? config.tableRows : (config.xColumn ? [config.xColumn] : []);
    const colDims = config.tableColumns?.length ? config.tableColumns : (config.groupBy ? [config.groupBy] : []);
    if (!rowDims.length || !rows || !resolveColumnPath) {
      return (
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', height: '100%', color: 'var(--color-text-muted)', fontSize: 13 }}>
          No data
        </div>
      );
    }
    const pivot = buildPivotTable(rows, rowDims, colDims, config.yColumn, config.aggregate, resolveColumnPath, config.table, config.tablePercentChange);

    // Apply row ordering — per-dimension sort takes priority over legacy rowOrder
    const rowDimSort = config.tableRowDimSort ?? [];
    const hasRowDimSort = rowDimSort.some(d => d && d !== 'none');
    if (hasRowDimSort) {
      pivot.rowKeys.sort((a, b) => {
        for (let i = 0; i < rowDims.length; i++) {
          const dir = rowDimSort[i] ?? 'none';
          if (dir === 'none') continue;
          const ka = dimSortKey(a[i], rowDims[i]);
          const kb = dimSortKey(b[i], rowDims[i]);
          const cmp = ka.localeCompare(kb);
          if (cmp !== 0) return dir === 'asc' ? cmp : -cmp;
        }
        return 0;
      });
    } else {
      const rowOrder = config.rowOrder ?? 'natural';
      if (rowOrder !== 'natural') {
        pivot.rowKeys.sort((a, b) => {
          if (rowOrder === 'label-asc' || rowOrder === 'label-desc') {
            const ka = a.map((v, i) => dimSortKey(v, rowDims[i])).join('\0');
            const kb = b.map((v, i) => dimSortKey(v, rowDims[i])).join('\0');
            return rowOrder === 'label-asc' ? ka.localeCompare(kb) : kb.localeCompare(ka);
          }
          const va = pivot.rowTotals.get(a.join('\0')) ?? 0;
          const vb = pivot.rowTotals.get(b.join('\0')) ?? 0;
          return rowOrder === 'value-asc' ? va - vb : vb - va;
        });
      }
    }

    // Apply column ordering — per-dimension sort takes priority over legacy colOrder
    const colDimSort = config.tableColDimSort ?? [];
    const hasColDimSort = colDimSort.some(d => d && d !== 'none');
    if (hasColDimSort && pivot.colKeys.length > 0) {
      pivot.colKeys.sort((a, b) => {
        for (let i = 0; i < colDims.length; i++) {
          const dir = colDimSort[i] ?? 'none';
          if (dir === 'none') continue;
          const ka = dimSortKey(a[i], colDims[i]);
          const kb = dimSortKey(b[i], colDims[i]);
          const cmp = ka.localeCompare(kb);
          if (cmp !== 0) return dir === 'asc' ? cmp : -cmp;
        }
        return 0;
      });
    } else {
      const colOrder = config.colOrder ?? 'natural';
      if (colOrder !== 'natural' && pivot.colKeys.length > 0) {
        pivot.colKeys.sort((a, b) => {
          if (colOrder === 'label-asc' || colOrder === 'label-desc') {
            const ka = a.map((v, i) => dimSortKey(v, colDims[i])).join('\0');
            const kb = b.map((v, i) => dimSortKey(v, colDims[i])).join('\0');
            return colOrder === 'label-asc' ? ka.localeCompare(kb) : kb.localeCompare(ka);
          }
          const va = pivot.colTotals.get(a.join('\0')) ?? 0;
          const vb = pivot.colTotals.get(b.join('\0')) ?? 0;
          return colOrder === 'value-asc' ? va - vb : vb - va;
        });
      }
    }
    const hasColDims = pivot.colKeys.length > 0;

    // Build label lookup for column paths (strips :feature suffix before lookup)
    const pathLabels = getColumnPaths ? new Map(getColumnPaths(config.table).map(p => [p.path, p.label])) : new Map<string, string>();
    const dimLabel = (dim: string) => {
      const path = stripFeature(dim);
      const feature = getFeature(dim);
      const fullLabel = pathLabels.get(path) ?? (path.includes(':') ? path.split(':')[0] : path);
      // Use only the last segment of the reference chain for brevity
      const base = fullLabel.includes(' → ') ? fullLabel.split(' → ').pop()! : fullLabel;
      const feat = feature ? DATE_FEATURES.find(f => f.value === feature)?.label : undefined;
      return feat ? `${base} (${feat})` : base;
    };

    const valueFormatter = (p: { value: number | null | undefined }) =>
      p.value !== null && p.value !== undefined ? formatValue(p.value, config) : '';

    const compare = config.tablePercentChange && hasColDims;
    const showTotalColumns = config.tableTotalPosition !== 'none';
    const subtotals: { field: string; indices: number[]; groupKey?: string }[] = [];

    // Build the headers and record which cells feed each subtotal together.
    // Numeric field IDs also keep dots in group labels out of AG Grid paths.
    const buildColGroup = (indices: number[], level: number): (ColDef | ColGroupDef)[] => {
      const groups = group(indices, i => pivot.colKeys[i][level]);
      const leaf = level === colDims.length - 1;
      return Array.from(groups).flatMap<ColDef | ColGroupDef>(([label, members]) => {
        const headerName = fmtDimVal(label, colDims[level]);
        const outer = compare && level === 0;
        const field = leaf ? `_col_${members[0]}` : `_subtotal_${subtotals.length}`;
        const value: ColDef = { headerName, field, sortable: true, type: 'numericColumn', valueFormatter };
        if (leaf && !outer) return value;
        if (!leaf && showTotalColumns) {
          const groupKey = outer || config.aggregate === 'countDistinct'
            ? pivot.colKeys[members[0]].slice(0, level + 1).join('\0') : undefined;
          subtotals.push({ field, indices: members, groupKey });
        }

        const summary: ColDef[] = [];
        if (leaf) summary.push({ ...value, context: { reportHeaderPath: [headerName, 'Total'] } });
        else if (showTotalColumns) summary.push({ ...value, headerName: 'Subtotal', cellStyle: subtotalCellStyle });
        const comparison = outer && pivot.comparisons.get(label);
        if (comparison) {
          summary.push({
            headerName: '% change', field: comparison.field, type: 'numericColumn', sortable: true,
            context: leaf ? { reportHeaderPath: [headerName, '% change'] } : undefined,
            headerTooltip: `Change from ${fmtDimVal(comparison.previous, colDims[0])}`,
            valueFormatter: p => formatPercent(p.value, true), initialWidth: 100, cellStyle: subtotalCellStyle,
          });
        }
        if (leaf) return summary;
        const details = buildColGroup(members, level + 1);
        return {
          headerName,
          children: config.tableTotalPosition === 'start' ? [...summary, ...details] : [...details, ...summary],
        };
      });
    };

    const totalCellStyle: CellStyle = { background: 'var(--color-surface-2)', fontWeight: 600 };
    const subtotalCellStyle: CellStyle = { background: 'var(--color-surface-2)', fontWeight: 500 };

    const dimColDefs: ColDef[] = rowDims.map((d, i) => ({
      headerName: dimLabel(d),
      field: `_dim_${i}`,
      pinned: 'left' as const,
      sortable: true,
    }));

    const valueColDefs: (ColDef | ColGroupDef)[] = hasColDims
      ? buildColGroup(pivot.colKeys.map((_, i) => i), 0)
      : [{
          headerName: config.aggregate === 'count' ? 'Count'
            : config.aggregate === 'countDistinct' ? `Count distinct · ${dimLabel(config.yColumn)}`
            : (config.yColumn ? dimLabel(config.yColumn) : 'Value'),
          field: '_val',
          sortable: true,
          type: 'numericColumn',
          valueFormatter,
        } as ColDef];

    const totalColDef = { headerName: 'Total', field: '_total', sortable: true, type: 'numericColumn', valueFormatter, cellStyle: totalCellStyle } as ColDef;

    const cumulative = new Map<string, string>();
    const withCumulative = (column: ColDef | ColGroupDef): (ColDef | ColGroupDef)[] => {
      if ('children' in column) return [{ ...column, children: column.children.flatMap(withCumulative) }];
      const source = column.field;
      if (!source || source.startsWith('_change_') || (!hasColDims && source === '_total')) return [column];
      const field = `_cumulative_${cumulative.size}`;
      cumulative.set(field, source);
      return [column, {
        headerName: 'Cumulative %', field, type: 'numericColumn', sortable: false,
        context: { reportHeaderPath: [column.headerName, 'Cumulative %'] },
        headerTooltip: `Running share of ${column.headerName} in displayed row order`,
        valueFormatter: p => formatPercent(p.value, false), initialWidth: 125, cellStyle: subtotalCellStyle,
      }];
    };
    const measures: (ColDef | ColGroupDef)[] = [
      ...(showTotalColumns && config.tableTotalPosition === 'start' ? [totalColDef] : []),
      ...valueColDefs,
      ...(showTotalColumns && config.tableTotalPosition !== 'start' ? [totalColDef] : []),
    ];

    const colDefs = [...dimColDefs, ...(config.tableCumulativePercent ? measures.flatMap(withCumulative) : measures)];

    // Use the same calculation for individual rows and the all-rows footer.
    const columnKeys = pivot.colKeys.map(ck => ck.join('\0'));
    const buildRow = (keys?: string[]) => {
      const row: Record<string, unknown> = {};
      const rowKey = keys?.join('\0');
      const getValue = (col: string) => rowKey === undefined
        ? pivot.colTotals.get(col) : pivot.cells.get(`${rowKey}\x01${col}`);
      if (keys) keys.forEach((v, i) => { row[`_dim_${i}`] = fmtDimVal(v, rowDims[i]); });
      else row._dim_0 = 'Total';
      row._total = rowKey === undefined ? pivot.grandTotal : pivot.rowTotals.get(rowKey) ?? 0;
      if (!hasColDims) row._val = row._total;
      columnKeys.forEach((key, i) => { row[`_col_${i}`] = getValue(key) ?? null; });
      for (const { field, indices, groupKey } of subtotals) {
        row[field] = groupKey !== undefined ? getValue(groupKey) ?? null
          : indices.reduce((sum, i) => sum + Number(row[`_col_${i}`]), 0);
      }
      for (const [current, { previous, field }] of pivot.comparisons) {
        row[field] = pivotPercentChange(getValue(previous), getValue(current));
      }
      return row;
    };
    const rowData = pivot.rowKeys.map(buildRow);
    const totalRow = showPivotTotalRow(config) ? buildRow() : undefined;

    return report
      ? <ReportPivotTable config={config} colDefs={colDefs} rowData={rowData} totalRow={totalRow} cumulative={cumulative} />
      : <PivotTableGrid config={config} colDefs={colDefs} rowData={rowData} totalRow={totalRow} cumulative={cumulative} />;
  }

  const transform = getChartYTransform(config);
  const isRolling = transform === 'rolling';
  const isCentered = isRolling && getChartRollingWindow(config)?.weighting === 'centered';
  const isRate = transform === 'rate' || isRolling;
  const noValues = transform !== 'value' && !data.some(point => point.values.some(value => value !== null));
  if (data.length === 0 || noValues) {
    const message = !isRate ? 'No data'
      : !rateUnit ? 'Choose a compatible numeric or date X column.'
      : isCentered ? 'A centered rolling average needs enough data on both sides of a plotted point.'
      : isRolling ? 'A rolling average needs observations spanning the full window.'
      : 'Rate of change needs at least two observations at different X values in a series.';
    return (
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', height: '100%', color: 'var(--color-text-muted)', fontSize: 13 }}>
        {message}
      </div>
    );
  }
  const xLabel = config.xLabel;
  const yLabel = config.yLabel || (rateUnit && `${isCentered ? 'Centered rolling average' : isRolling ? 'Rolling average' : 'Change'} per ${rateUnit}`);
  const margin = {
    top: 4,
    right: 16,
    bottom: xLabel ? 28 : 4,
    left: yLabel ? 16 : 0,
  };
  const xFeature = getFeature(config.xColumn);
  const monthDay = xFeature === 'monthday';
  const numericX = monthDay || isIntegerDateFeature(xFeature);
  // Recharts uses observed X values as ticks by default. Ask D3 for calendar intervals on dense axes.
  const calendarTicks = monthDay && data.length > 12
    ? utcTicks(new Date(data[0].x), new Date(data[data.length - 1].x), 12).map(Number) : undefined;
  const xTickFormatter = monthDay ? formatMonthDay
    : xFeature === 'yearmonth' ? (v: string | number) => fmtDimVal(String(v), config.xColumn) : undefined;
  const seriesName = (key: string) => config.groupBy?.endsWith(':monthday') ? formatMonthDay(key) : key;
  const xAxisLabel = xLabel ? { value: xLabel, position: 'insideBottom' as const, offset: -8, fontSize: 11, fill: 'var(--color-text-muted)' } : undefined;
  const yAxisLabel = yLabel ? { value: yLabel, angle: -90, position: 'insideLeft' as const, offset: 8, fontSize: 11, fill: 'var(--color-text-muted)' } : undefined;
  const xAxis = (
    <XAxis
      dataKey="x"
      name={config.type === 'scatter' ? DATE_FEATURES.find(option => option.value === xFeature)?.label ?? config.xColumn : undefined}
      type={numericX && data.length > 1 ? 'number' : 'category'}
      domain={numericX ? ['dataMin', 'dataMax'] : undefined}
      allowDecimals={!numericX}
      scale={monthDay && data.length > 1 ? 'utc' : 'auto'}
      ticks={calendarTicks}
      interval={numericX ? 'preserveStartEnd' : 'preserveEnd'}
      minTickGap={monthDay ? 12 : 5}
      niceTicks="none"
      padding={numericX && config.type === 'bar' ? 'no-gap' : undefined}
      tick={{ fontSize: 11, fill: 'var(--color-text)' }}
      stroke="var(--color-border)"
      label={xAxisLabel}
      tickFormatter={xTickFormatter}
    />
  );
  const hasValueFormat = !!(config.valueCalc || config.valueFormat || config.yModifier);
  const yTickFormatter = hasValueFormat ? (v: number) => formatValue(v, config)
    : isRate ? (v: number) => RATE_FORMAT.format(v) : undefined;
  const tooltipFormatter = yTickFormatter ? (v: unknown) => [yTickFormatter(Number(v)), undefined] : undefined;
  const tooltipLabelFormatter = xTickFormatter
    ? (label: React.ReactNode) => typeof label === 'string' || typeof label === 'number' ? xTickFormatter(label) : label
    : undefined;
  const tooltipStyle: React.CSSProperties = {
    background: 'var(--color-surface)',
    border: '1px solid var(--color-border)',
    borderRadius: 6,
    color: 'var(--color-text)',
    fontSize: 12,
  };
  const hasSinglePoint = (seriesIndex: number) => {
    if (transform === 'value') return numericX && data.length === 1;
    const first = data.findIndex(point => point.values[seriesIndex] !== null);
    return first !== -1 && !data.some((point, index) => index > first && point.values[seriesIndex] !== null);
  };

  if (config.type === 'pie') {
    const label = config.showPieValue || config.showPiePercentage ? (slice: PieLabelRenderProps) => {
      const { value, percent, fill } = slice;
      if (!percent || value <= 0) return null;
      const viewBox = { ...slice, clockWise: slice.endAngle < slice.startAngle };
      const color = tinycolor.mostReadable(fill ?? '', ['#111', '#fff']).toHexString();
      const offset = config.showPieValue && config.showPiePercentage ? 7 : 0;
      return (
        <g fontSize={12} fontWeight={600} pointerEvents="none">
          {config.showPieValue && <Label viewBox={viewBox} position="inside" dy={-offset} fill={color} value={formatValue(value, config)} />}
          {config.showPiePercentage && <Label viewBox={viewBox} position="inside" dy={offset} fill={color} value={percentFormat.format(percent)} />}
        </g>
      );
    } : false;
    const split = config.groupBy;
    const rings = split ? splitPieData(data) : undefined;
    const pieData = data.map((d, i) => ({
      name: fmtDimVal(String(d.x), config.xColumn),
      value: rings?.inner[i] ?? d.values[0] ?? 0,
      fill: colorAt(i),
    }));
    const outer = split && rings?.outer.map(({ parent, series, value }) => ({
      parent, subcategory: fmtDimVal(seriesKeys[series], split),
      name: `${pieData[parent].name} → ${fmtDimVal(seriesKeys[series], split)}`,
      value,
      fill: interpolateRgb(pieData[parent].fill, '#fff')(0.12 + 0.48 * series / Math.max(1, seriesKeys.length - 1)),
    }));
    return (
      <ResponsiveContainer width="100%" height="100%">
        <PieChart>
          <Pie {...outline} label={label} labelLine={false} isAnimationActive={false} data={pieData} dataKey="value" nameKey="name" outerRadius={split ? '54%' : '70%'} />
          {outer && <Pie {...outline} label={label} labelLine={false} isAnimationActive={false} data={outer} dataKey="value" nameKey="name"
            innerRadius="55%" outerRadius="88%" />}
          <Tooltip formatter={tooltipFormatter} contentStyle={tooltipStyle} />
          {outer ? <SplitPieLegend categories={pieData} segments={outer} order={config.legendOrder} />
            : <ChartLegend labels={pieData.map(entry => entry.name)} order={config.legendOrder} report={report} />}
        </PieChart>
      </ResponsiveContainer>
    );
  }

  if (config.type === 'scatter') {
    return (
      <ResponsiveContainer width="100%" height="100%">
        <ScatterChart margin={margin}>
          <CartesianGrid strokeDasharray="3 3" stroke="var(--color-border)" />
          {xAxis}
          <YAxis dataKey="values[0]" name={config.yColumn} tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
          <Tooltip cursor={{ strokeDasharray: '3 3' }} contentStyle={tooltipStyle}
            formatter={(value, _name, item) => item.dataKey === 'x'
              ? xTickFormatter?.(typeof value === 'number' ? value : String(value)) ?? String(value)
              : yTickFormatter?.(Number(value)) ?? String(value)} />
          <Scatter {...outline} isAnimationActive={false} data={data.filter(point => point.values[0] !== null)} fill={colors[0]} />
        </ScatterChart>
      </ResponsiveContainer>
    );
  }

  const legend = seriesKeys.length > 1 && (
    <ChartLegend labels={seriesKeys.map(seriesName)} order={config.legendOrder} report={report} />
  );
  if (config.type === 'bar') {
    return (
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={data} margin={margin} barGap={config.groupBy && !config.stacked ? 0 : undefined}>
          <CartesianGrid strokeDasharray="3 3" stroke="var(--color-border)" />
          {xAxis}
          <YAxis tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
          <Tooltip formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} cursor={false} />
          {legend}
          {seriesKeys.map((k, i) => (
            <Bar key={k} isAnimationActive={false} dataKey={`values[${i}]`} name={seriesName(k)}
              fill={colorAt(i)} {...outline} radius={config.stacked ? undefined : [3, 3, 0, 0]}
              stackId={config.stacked ? 'stack' : undefined} />
          ))}
        </BarChart>
      </ResponsiveContainer>
    );
  }

  if (config.type === 'line') {
    return (
      <ResponsiveContainer width="100%" height="100%">
        <LineChart data={data} margin={margin}>
          <CartesianGrid strokeDasharray="3 3" stroke="var(--color-border)" />
          {xAxis}
          <YAxis tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
          <Tooltip formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} />
          {legend}
          {seriesKeys.map((k, i) => (
            <Line
              key={k}
              isAnimationActive={false}
              type="monotone"
              dataKey={`values[${i}]`}
              name={seriesName(k)}
              stroke={colorAt(i)}
              strokeWidth={2}
              connectNulls={isRate || monthDay}
              dot={hasSinglePoint(i)}
            />
          ))}
        </LineChart>
      </ResponsiveContainer>
    );
  }

  // area (stacked via config.stacked, or legacy area-stacked type)
  const areaStacked = config.stacked || (config.type as string) === 'area-stacked';
  return (
    <ResponsiveContainer width="100%" height="100%">
      <AreaChart data={data} margin={margin}>
        <CartesianGrid strokeDasharray="3 3" stroke="var(--color-border)" />
        {xAxis}
        <YAxis tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
        <Tooltip formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} />
        {legend}
        {seriesKeys.map((k, i) => (
          <Area
            key={k}
            isAnimationActive={false}
            type="monotone"
            dataKey={`values[${i}]`} name={seriesName(k)}
            stroke={colorAt(i)}
            connectNulls={monthDay}
            fill={stackedReport && areaStacked ? colorAt(i) : colorAt(i) + '33'}
            strokeWidth={stackedReport && areaStacked ? 1 : 2}
            dot={isRate || hasSinglePoint(i)}
            stackId={areaStacked ? 'stack' : undefined}
          />
        ))}
      </AreaChart>
    </ResponsiveContainer>
  );
};

// ── Chart mounting and memoization ──────────────────────────────────────────

const LazyMount: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const ref = useRef<HTMLDivElement | null>(null);
  const [visible, setVisible] = useState(false);
  useEffect(() => {
    const el = ref.current;
    if (!el || visible) return;
    if (typeof IntersectionObserver === 'undefined') { setVisible(true); return; }
    const observer = new IntersectionObserver(entries => {
      if (entries.some(e => e.isIntersecting)) { setVisible(true); observer.disconnect(); }
    }, { rootMargin: '300px 0px' });
    observer.observe(el);
    return () => observer.disconnect();
  }, [visible]);
  return <div ref={ref} style={{ height: '100%' }}>{visible ? children : null}</div>;
};

const ChartRenderer = React.memo(ChartRendererInner, (prev, next) =>
  prev.config === next.config
  && prev.data === next.data
  && prev.seriesKeys === next.seriesKeys
  && prev.reportColors === next.reportColors
  && prev.rateUnit === next.rateUnit
  && prev.rows === next.rows
  && prev.revision === next.revision
  && prev.report === next.report
  && prev.getColumnPaths === next.getColumnPaths
  && prev.resolveColumnPath === next.resolveColumnPath);

// ── Main page ─────────────────────────────────────────────────────────────────

export function ReportChart({ config, state }: {
  config: ChartConfig; state: UseAppStateReturn;
}) {
  const { getRows, getColumnPaths, resolveColumnPath, revision } = state;
  const sourceRows = getRows(config.table);
  // Referenced tables can change without replacing the source rows.
  const plot = useMemo(() => {
    const filters = getChartFilters(config, getColumnPaths(config.table));
    const rows = applyChartFilters(sourceRows, filters, config.reportFilters ?? {}, resolveColumnPath, config.table);
    const plot = buildPlotData(config, rows, resolveColumnPath, { getColumnPaths });
    const reportColors = getReportColorIndices(config, sourceRows, plot.data, plot.seriesKeys, resolveColumnPath);
    return { rows, revision, ...plot, reportColors };
  }, [sourceRows, config, getColumnPaths, resolveColumnPath, revision]);

  return <ChartRenderer config={config} {...plot} resolveColumnPath={resolveColumnPath}
    getColumnPaths={getColumnPaths} report />;
}

export const ChartSheetPage: React.FC<{ state: UseAppStateReturn }> = ({ state }) => {
  const { chartId } = useParams<{ bookId?: string; chartId: string }>();
  const chartSheet = chartId ? state.getChartSheet(chartId) : undefined;
  const [isNarrowScreen, setIsNarrowScreen] = useState(() => window.matchMedia('(max-width: 600px)').matches);

  const [charts, setCharts] = useState<ChartConfig[]>(() => chartSheet?.charts ?? []);
  const [layout, setLayout] = useState<ChartLayoutItem[]>(() => chartSheet?.layout ?? []);
  const [editingChart, setEditingChart] = useState<ChartConfig | null>(null);
  const [isNewChart, setIsNewChart] = useState(false);
  const [filterValues, setFilterValues] = useState<Record<string, ChartFilterValues>>(() =>
    getInitialChartFilterValues(chartSheet?.charts ?? []));

  useEffect(() => {
    const mediaQuery = window.matchMedia('(max-width: 600px)');
    const updateScreenWidth = (event: MediaQueryListEvent) => setIsNarrowScreen(event.matches);
    mediaQuery.addEventListener('change', updateScreenWidth);
    return () => mediaQuery.removeEventListener('change', updateScreenWidth);
  }, []);

  const canEdit = state.activeBookRole === 'owner' || state.activeBookRole === 'editor';
  const [searchParams, setSearchParams] = useSearchParams();
  const editLayout = searchParams.get('editLayout') === '1';

  // Trigger add-chart modal from header button via ?addChart=1 param
  useEffect(() => {
    if (searchParams.get('addChart') === '1') {
      setSearchParams(prev => { const n = new URLSearchParams(prev); n.delete('addChart'); return n; }, { replace: true });
      handleAddChart();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [searchParams.get('addChart')]);

  // Sync local state from app state when chartSheet first loads (async) or when navigating to a different chart
  useEffect(() => {
    if (chartSheet) {
      setCharts(chartSheet.charts);
      setLayout(chartSheet.layout);
      setFilterValues(getInitialChartFilterValues(chartSheet.charts));
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [chartId, !!chartSheet]);

  const saveTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  const scheduleSave = useCallback((nextCharts: ChartConfig[], nextLayout: ChartLayoutItem[]) => {
    if (!chartId) return;
    if (saveTimerRef.current) clearTimeout(saveTimerRef.current);
    saveTimerRef.current = setTimeout(() => {
      void state.updateChartSheet(chartId, nextCharts, nextLayout);
    }, 800);
  }, [chartId, state]);

  const handleLayoutChange = useCallback((newLayout: readonly ChartLayoutItem[]) => {
    const nextLayout: ChartLayoutItem[] = newLayout.map(({ i, x, y, w, h }) => ({ i, x, y, w, h }));
    const unchanged = nextLayout.length === layout.length && nextLayout.every((item, index) => {
      const previous = layout[index];
      return item.i === previous.i && item.x === previous.x && item.y === previous.y
        && item.w === previous.w && item.h === previous.h;
    });
    if (unchanged) return;
    setLayout(nextLayout);
    if (canEdit && editLayout) scheduleSave(charts, nextLayout);
  }, [canEdit, charts, editLayout, layout, scheduleSave]);

  const handleAddChart = () => {
    setEditingChart(newChart(state));
    setIsNewChart(true);
  };

  const handleSaveChart = useCallback((config: ChartConfig) => {
    setEditingChart(null);
    setCharts(prevCharts => {
      setLayout(prevLayout => {
        const nextCharts = isNewChart ? [...prevCharts, config] : prevCharts.map(c => c.id === config.id ? config : c);
        const nextLayout = isNewChart
          ? [...prevLayout, { i: config.id, x: (prevLayout.length * 6) % 12, y: Infinity, w: 6, h: 8 }]
          : prevLayout;
        scheduleSave(nextCharts, nextLayout);
        return nextLayout;
      });
      return isNewChart ? [...prevCharts, config] : prevCharts.map(c => c.id === config.id ? config : c);
    });
  }, [isNewChart, scheduleSave]);

  const handleDeleteChart = useCallback((id: string) => {
    setCharts(prevCharts => {
      setLayout(prevLayout => {
        const nextCharts = prevCharts.filter(c => c.id !== id);
        const nextLayout = prevLayout.filter(l => l.i !== id);
        scheduleSave(nextCharts, nextLayout);
        return nextLayout;
      });
      return prevCharts.filter(c => c.id !== id);
    });
  }, [scheduleSave]);

  const rowData = useSheetRows(state, charts.map(chart => chart.table));
  const chartData = useMemo(() => {
    const result = new Map<string, {
      filteredRows: Row[];
      data: ChartDatum[];
      seriesKeys: string[];
      rateUnit?: string;
      filters: ChartFilter[];
      distinct: Record<string, string[]>;
    }>();
    for (const chart of charts) {
      const rows = state.getRows(chart.table);
      const filters = getChartFilters(chart, state.getColumnPaths(chart.table));
      const filteredRows = applyChartFilters(rows, filters, filterValues[chart.id] ?? {}, state.resolveColumnPath, chart.table);
      const { data, seriesKeys, rateUnit } = buildPlotData(chart, filteredRows, state.resolveColumnPath, {
        allRows: rows, getColumnPaths: state.getColumnPaths,
      });
      const distinct: Record<string, string[]> = {};
      for (const filter of filters) {
        if (filter.type === 'range') continue;
        distinct[filter.key] = getChartFilterValues(rows, filter, state.resolveColumnPath, chart.table)
          .sort((a, b) => dimSortKey(a, filter.expression).localeCompare(dimSortKey(b, filter.expression)));
      }
      result.set(chart.id, { filteredRows, data, seriesKeys, rateUnit, filters, distinct });
    }
    return result;
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [charts, filterValues, state.revision, state.resolveColumnPath, state.getColumnPaths]);

  if (rowData.loading) {
    return (
      <div className="empty-state-main" role="status">
        {rowData.error ? (
          <>
            <p>{rowData.error}</p>
            <button className="btn-secondary" onClick={rowData.retry}>Retry</button>
          </>
        ) : 'Loading chart data…'}
      </div>
    );
  }

  if (!chartId || !chartSheet) {
    return (
      <div className="app-body">
        <div className="main-content">
          <div className="empty-state-main"><h2>Chart sheet not found</h2></div>
        </div>
      </div>
    );
  }

  return (
    <div className="app-body" style={{ display: 'flex', flexDirection: 'column', overflow: 'hidden' }}>
      {editingChart && (
        <ChartConfigModal
          config={editingChart}
          isNew={isNewChart}
          tableIds={state.tableIds}
          getColumnPaths={state.getColumnPaths}
          onSave={handleSaveChart}
          onClose={() => setEditingChart(null)}
        />
      )}
      <div className="chart-sheet-canvas" style={{ flex: 1, overflowY: 'auto' }}>
        {charts.length === 0 ? (
          <div className="empty-state-main" style={{ minHeight: 320 }}>
            <h2>No charts yet</h2>
            {canEdit && state.tableIds.length > 0 && (
              <button className="btn-primary" onClick={handleAddChart}>Add your first chart</button>
            )}
            {state.tableIds.length === 0 && (
              <p style={{ color: 'var(--color-text-muted)' }}>Create a table first to add charts.</p>
            )}
          </div>
        ) : (
          <RGL
            layout={layout}
            cols={12}
            rowHeight={40}
            margin={[isNarrowScreen ? 4 : 12, 12]}
            onLayoutChange={handleLayoutChange}
            draggableHandle=".chart-drag-handle"
            draggableCancel=".chart-controls, button, input, select, textarea, a, [role='combobox']"
            isDraggable={canEdit && editLayout}
            isResizable={canEdit && editLayout}
          >
            {charts.map(chart => {
              const { filteredRows, data, seriesKeys, rateUnit, filters, distinct } = chartData.get(chart.id)!;
              return (
                <div
                  key={chart.id}
                  style={{
                    background: 'var(--color-surface)',
                    border: '1px solid var(--color-border)',
                    borderRadius: 8,
                    display: 'flex',
                    flexDirection: 'column',
                    overflow: 'hidden',
                    maxHeight: 'calc(100dvh - 80px)',
                  }}
                >
                  <div
                    style={{
                      padding: '6px 12px',
                      borderBottom: '1px solid var(--color-border)',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 4,
                      flexShrink: 0,
                      userSelect: 'none',
                    }}
                  >
                    <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between' }}>
                      <span className="chart-drag-handle" style={{ flex: 1, minWidth: 0, minHeight: 36, lineHeight: '36px', touchAction: editLayout ? 'none' : 'auto', cursor: editLayout ? 'grab' : 'default', fontWeight: 600, fontSize: 13, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                        {chart.title}
                      </span>
                      {canEdit && (
                        <div className="chart-controls" style={{ display: 'flex', gap: 4, flexShrink: 0 }}>
                          {editLayout && (
                            <button
                              onClick={() => handleDeleteChart(chart.id)}
                              style={{ background: 'none', border: 'none', cursor: 'pointer', color: 'var(--color-danger)', padding: '6px 10px', minHeight: 44, minWidth: 44, touchAction: 'manipulation', fontSize: 12, borderRadius: 4 }}
                              title="Delete chart"
                            >Delete</button>
                          )}
                          <button
                            onClick={() => { setEditingChart(chart); setIsNewChart(false); }}
                            style={{ background: 'none', border: 'none', cursor: 'pointer', color: 'var(--color-text-muted)', padding: '6px 10px', minHeight: 44, minWidth: 44, touchAction: 'manipulation', fontSize: 12, borderRadius: 4 }}
                          >Edit</button>
                        </div>
                      )}
                    </div>
                    {filters.length > 0 && (
                      <div className="chart-controls chart-filter-controls">
                        {filters.map(filter => (
                          <ChartFilterControl
                            key={filter.key}
                            filter={filter}
                            value={filterValues[chart.id]?.[filter.key]}
                            options={distinct[filter.key] ?? []}
                            onChange={value => setFilterValues(prev => ({
                              ...prev,
                              [chart.id]: { ...prev[chart.id], [filter.key]: value },
                            }))}
                          />
                        ))}
                      </div>
                    )}
                  </div>
                  <div style={{ flex: 1, minHeight: 0, padding: '8px 4px 4px' }}>
                    <LazyMount>
                    <ChartRenderer
                      config={chart}
                      data={data}
                      seriesKeys={seriesKeys}
                      rateUnit={rateUnit}
                      rows={filteredRows}
                      revision={state.revision}
                      resolveColumnPath={state.resolveColumnPath}
                      getColumnPaths={state.getColumnPaths}
                      onSortChange={sort => {
                        setCharts(prev => {
                          const next = prev.map(c => c.id === chart.id ? { ...c, tableSort: sort } : c);
                          scheduleSave(next, layout);
                          return next;
                        });
                      }}
                    />
                    </LazyMount>
                  </div>
                </div>
              );
            })}
          </RGL>
        )}
      </div>
    </div>
  );
};
