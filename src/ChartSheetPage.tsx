import React, { useState, useCallback, useEffect, useRef, useMemo } from 'react';
import { parseISO } from 'date-fns/parseISO';
import { useSheetRows } from './useSheetRows';
import { useParams, useSearchParams } from 'react-router-dom';
import Select from 'react-select';
import { dialogSelectStyles } from './selectStyles';
import GridLayout, { WidthProvider } from 'react-grid-layout/legacy';
import 'react-grid-layout/css/styles.css';
import 'react-resizable/css/styles.css';
import {
  BarChart, Bar, LineChart, Line, AreaChart, Area, PieChart, Pie, Cell,
  ScatterChart, Scatter, XAxis, YAxis, CartesianGrid, Tooltip, Legend,
  ResponsiveContainer,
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
import { applyChartFilter, buildPivotTable, buildPlotData, dimSortKey, getChartYTransform, type ChartDatum } from './chartData';
import { ChartConfigModal } from './ChartConfigModal';
import { DATE_FEATURES, applyColumnExpression, formatColumnExpression, getFeature, stripFeature } from './columnExpressions';

const RGL = WidthProvider(GridLayout);
const CHART_COLORS = ['#6366f1', '#22d3ee', '#f59e0b', '#10b981', '#ef4444', '#8b5cf6', '#f97316', '#06b6d4'];

const MONTH_YEAR_FORMAT = new Intl.DateTimeFormat(undefined, { month: 'short', year: 'numeric' });
const RATE_FORMAT = new Intl.NumberFormat(undefined, { maximumSignificantDigits: 6 });

// Format a numeric value using chartFormat (calc + template), falling back to legacy ColumnModifier
function formatValue(n: number, config: Pick<ChartConfig, 'valueFormat' | 'yModifier'>): string {
  return applyChartValueFormat(n, config);
}

// helper: format a pivot display value (handles yearmonth -> MMM YYYY)
function fmtDimVal(val: string, dim: string): string {
  if (dim.endsWith(':yearmonth')) {
    const d = new Date(val);
    if (!isNaN(d.getTime())) return d.toLocaleString('default', { month: 'short', year: 'numeric' });
  }
  return val || '—';
}

// ── Chart renderer ───────────────────────────────────────────────────────────

// ── Pivot Table Grid ──────────────────────────────────────────────────────────

const PivotTableGrid: React.FC<{
  config: ChartConfig;
  colDefs: (ColDef | ColGroupDef)[];
  rowData: Record<string, unknown>[];
  totalRow: Record<string, unknown>;
}> = ({ colDefs, rowData, totalRow }) => {
  const [pivotCellStats, setPivotCellStats] = useState<SelectionStats | null>(null);
  const pivotGridRef = useRef<AgGridReact>(null);
  const wrapperRef = useRef<HTMLDivElement>(null);
  const selectionRef = useRef<{ minRow: number; maxRow: number; minColIdx: number; maxColIdx: number } | null>(null);
  const colOrderRef = useRef<string[]>([]);

  const pivotGridTheme = themeQuartz.withParams({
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
        pinnedBottomRowData={[totalRow]}
        defaultColDef={defaultColDef}
        getRowStyle={params => params.node.rowPinned === 'bottom' ? { background: 'var(--color-surface-2)', fontWeight: 600 } : undefined}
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

function ReportPivotTable({ config, colDefs, rowData, totalRow }: {
  config: ChartConfig;
  colDefs: (ColDef | ColGroupDef)[];
  rowData: Record<string, unknown>[];
  totalRow: Record<string, unknown>;
}) {
  const headers: { label?: string; colSpan: number; group: boolean }[][] = [];
  const columns: { field: string; numeric: boolean }[] = [];

  function addHeader(column: ColDef | ColGroupDef, depth: number): number {
    const row = headers[depth] ?? (headers[depth] = []);
    if ('children' in column) {
      const colSpan = column.children.reduce((count, child) => count + addHeader(child, depth + 1), 0);
      row.push({ label: column.headerName, colSpan, group: true });
      return colSpan;
    }
    if (!column.field) return 0;
    columns.push({ field: column.field, numeric: column.type === 'numericColumn' });
    row.push({ label: column.headerName, colSpan: 1, group: false });
    return 1;
  }

  colDefs.forEach(column => addHeader(column, 0));

  return (
    <table>
      <thead>
        {headers.map((row, depth) => (
          <tr key={depth}>
            {row.map(({ label, colSpan, group }, index) => (
              <th key={index} colSpan={colSpan} rowSpan={group ? 1 : headers.length - depth}
                scope={group ? undefined : 'col'}>{label}</th>
            ))}
          </tr>
        ))}
      </thead>
      <tbody>
        {[...rowData, totalRow].map((row, index) => (
          <tr key={index} className={row === totalRow ? 'report-pivot-total' : undefined}>
            {columns.map(({ field, numeric }) => {
              const value = row[field];
              if (!numeric && field === '_dim_0') return <th key={field} scope="row">{String(value ?? '')}</th>;
              return <td key={field} className={numeric ? 'report-pivot-value' : undefined}>
                {typeof value === 'number' ? formatValue(value, config) : String(value ?? '')}
              </td>;
            })}
          </tr>
        ))}
      </tbody>
    </table>
  );
}

// ── Chart Renderer ────────────────────────────────────────────────────────────

const ChartRendererInner: React.FC<{
  config: ChartConfig;
  data: ChartDatum[];
  seriesKeys: string[];
  rateUnit?: string;
  rows?: Row[];
  resolveColumnPath?: (tableName: string, row: Row, path: string) => string;
  getColumnPaths?: (tableId: string) => { path: string; label: string; type?: string }[];
  onSortChange?: (sort: { key: string; dir: 'asc' | 'desc' } | undefined) => void;
  revision?: number;
  report?: boolean;
}> = ({ config, data, seriesKeys, rateUnit, rows, resolveColumnPath, getColumnPaths, report }) => {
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
    const pivot = buildPivotTable(rows, rowDims, colDims, config.yColumn, config.aggregate, resolveColumnPath, config.table);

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

    // Precompute subtotal fields for each group prefix at non-leaf levels
    // field key: `_subtotal_<prefix joined with \x01>`; value: array of _col_N indices in that group
    const subtotalMap = new Map<string, number[]>();
    if (hasColDims && colDims.length > 1) {
      const prefixSeen = new Set<string>();
      for (const ck of pivot.colKeys) {
        for (let lvl = 0; lvl < colDims.length - 1; lvl++) {
          const prefix = ck.slice(0, lvl + 1);
          const stKey = `_subtotal_${prefix.join('\x01')}`;
          if (!prefixSeen.has(stKey)) {
            prefixSeen.add(stKey);
            subtotalMap.set(stKey, pivot.colKeys
              .map((ck2, ci2) => prefix.every((v, i) => ck2[i] === v) ? ci2 : -1)
              .filter(i => i >= 0));
          }
        }
      }
    }

    // Build AG Grid rowData
    const rowData = pivot.rowKeys.map(rk => {
      const rowJoined = rk.join('\0');
      const row: Record<string, unknown> = {};
      rk.forEach((v, i) => { row[`_dim_${i}`] = fmtDimVal(v, rowDims[i]); });
      if (hasColDims) {
        pivot.colKeys.forEach((ck, ci) => {
          const colJoined = ck.join('\0');
          const val = pivot.cells.get(`${rowJoined}\x01${colJoined}`);
          row[`_col_${ci}`] = val ?? null;
        });
        for (const [stKey, indices] of subtotalMap) {
          row[stKey] = indices.reduce((s, ci) => { const v = row[`_col_${ci}`]; return s + (typeof v === 'number' ? v : 0); }, 0);
        }
      } else {
        row['_val'] = pivot.cells.get(`${rowJoined}\x01`) ?? pivot.rowTotals.get(rowJoined) ?? 0;
      }
      row['_total'] = pivot.rowTotals.get(rowJoined) ?? 0;
      return row;
    });

    // Pinned bottom totals row
    const totalRow: Record<string, unknown> = { _dim_0: 'Total' };
    rowDims.slice(1).forEach((_, i) => { totalRow[`_dim_${i + 1}`] = ''; });
    if (hasColDims) {
      pivot.colKeys.forEach((ck, ci) => {
        totalRow[`_col_${ci}`] = pivot.colTotals.get(ck.join('\0')) ?? null;
      });
      for (const [stKey, indices] of subtotalMap) {
        totalRow[stKey] = indices.reduce((s, ci) => { const v = totalRow[`_col_${ci}`]; return s + (typeof v === 'number' ? v : 0); }, 0);
      }
    } else {
      totalRow['_val'] = pivot.grandTotal;
    }
    totalRow['_total'] = pivot.grandTotal;

    // Recursively build nested column defs for multi-level column dimensions
    // Adds a Subtotal column at the start or end of each group when colDims.length > 1, per tableTotalPosition
    const buildColGroup = (keys: string[][], level: number, prefix: string[]): (ColDef | ColGroupDef)[] => {
      const filtered = keys.filter(ck => prefix.every((v, i) => ck[i] === v));
      if (level === colDims.length - 1) {
        return filtered.map(ck => ({
          headerName: fmtDimVal(ck[level], colDims[level]),
          field: `_col_${pivot.colKeys.indexOf(ck)}`,
          sortable: true,
          type: 'numericColumn',
          valueFormatter,
        } as ColDef));
      }
      const seen = new Set<string>();
      const groups: ColGroupDef[] = [];
      for (const ck of filtered) {
        if (!seen.has(ck[level])) {
          seen.add(ck[level]);
          const groupPrefix = [...prefix, ck[level]];
          const stKey = `_subtotal_${groupPrefix.join('\x01')}`;
          const subtotalColDef = { headerName: 'Subtotal', field: stKey, sortable: true, type: 'numericColumn', valueFormatter, cellStyle: subtotalCellStyle } as ColDef;
          const nestedColDefs = buildColGroup(keys, level + 1, groupPrefix);
          groups.push({
            headerName: fmtDimVal(ck[level], colDims[level]),
            children: config.tableTotalPosition === 'start' ? [subtotalColDef, ...nestedColDefs] : [...nestedColDefs, subtotalColDef],
          } as ColGroupDef);
        }
      }
      return groups;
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
      ? buildColGroup(pivot.colKeys, 0, [])
      : [{
          headerName: config.aggregate === 'count' ? 'Count' : (config.yColumn ? dimLabel(config.yColumn) : 'Value'),
          field: '_val',
          sortable: true,
          type: 'numericColumn',
          valueFormatter,
        } as ColDef];

    const totalColDef = { headerName: 'Total', field: '_total', sortable: true, type: 'numericColumn', valueFormatter, cellStyle: totalCellStyle } as ColDef;

    const colDefs: (ColDef | ColGroupDef)[] = [
      ...dimColDefs,
      ...(config.tableTotalPosition === 'start' ? [totalColDef, ...valueColDefs] : [...valueColDefs, totalColDef]),
    ];

    return report
      ? <ReportPivotTable config={config} colDefs={colDefs} rowData={rowData} totalRow={totalRow} />
      : <PivotTableGrid config={config} colDefs={colDefs} rowData={rowData} totalRow={totalRow} />;
  }

  const isRate = getChartYTransform(config) === 'rate';
  const noRateValues = isRate && !data.some(point => point.values.some(value => value !== null));
  if (data.length === 0 || noRateValues) {
    const message = !isRate ? 'No data' : rateUnit
      ? 'Rate of change needs at least two observations at different X values in a series.'
      : 'Choose a numeric or date X column for rate of change.';
    return (
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', height: '100%', color: 'var(--color-text-muted)', fontSize: 13 }}>
        {message}
      </div>
    );
  }
  const xLabel = config.xLabel;
  const yLabel = config.yLabel || (rateUnit && `Change per ${rateUnit}`);
  const margin = {
    top: 4,
    right: 16,
    bottom: xLabel ? 28 : 4,
    left: yLabel ? 16 : 0,
  };
  const xIsYearMonth = config.xColumn?.endsWith(':yearmonth') ?? false;
  const xTickFormatter = xIsYearMonth
    ? (v: string) => { const d = parseISO(v); return isNaN(d.getTime()) ? v : MONTH_YEAR_FORMAT.format(d); }
    : undefined;
  const xAxisLabel = xLabel ? { value: xLabel, position: 'insideBottom' as const, offset: -8, fontSize: 11, fill: 'var(--color-text-muted)' } : undefined;
  const yAxisLabel = yLabel ? { value: yLabel, angle: -90, position: 'insideLeft' as const, offset: 8, fontSize: 11, fill: 'var(--color-text-muted)' } : undefined;
  const hasValueFormat = !!(config.valueFormat || config.yModifier);
  const yTickFormatter = hasValueFormat ? (v: number) => formatValue(v, config)
    : isRate ? (v: number) => RATE_FORMAT.format(v) : undefined;
  const tooltipFormatter = yTickFormatter ? (v: unknown) => [yTickFormatter(Number(v)), undefined] : undefined;
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const tooltipLabelFormatter = xTickFormatter ? (label: any) => xTickFormatter(String(label)) : undefined;
  const tooltipStyle: React.CSSProperties = {
    background: 'var(--color-surface)',
    border: '1px solid var(--color-border)',
    borderRadius: 6,
    color: 'var(--color-text)',
    fontSize: 12,
  };

  if (config.type === 'pie') {
    const pieData = data.map((d, i) => ({
      name: String(d.x ?? ''),
      value: d.values[0] ?? 0,
      fill: CHART_COLORS[i % CHART_COLORS.length],
    }));
    return (
      <ResponsiveContainer width="100%" height="100%">
        <PieChart>
          <Pie isAnimationActive={false} data={pieData} dataKey="value" nameKey="name" cx="50%" cy="50%" outerRadius="70%">
            {pieData.map((entry, i) => <Cell key={i} fill={entry.fill} />)}
          </Pie>
          <Tooltip contentStyle={tooltipStyle} />
          <Legend />
        </PieChart>
      </ResponsiveContainer>
    );
  }

  if (config.type === 'scatter') {
    return (
      <ResponsiveContainer width="100%" height="100%">
        <ScatterChart margin={margin}>
          <CartesianGrid strokeDasharray="3 3" stroke="var(--color-border)" />
          <XAxis dataKey="x" name={config.xColumn} tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" label={xAxisLabel} tickFormatter={xTickFormatter} />
          <YAxis dataKey="values[0]" name={config.yColumn} tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
          <Tooltip cursor={{ strokeDasharray: '3 3' }} formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} />
          <Scatter isAnimationActive={false} data={isRate ? data.filter(point => point.values[0] !== null) : data} fill={CHART_COLORS[0]} />
        </ScatterChart>
      </ResponsiveContainer>
    );
  }

  if (config.type === 'bar') {
    return (
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={data} margin={margin} barGap={config.groupBy && !config.stacked ? 0 : undefined}>
          <CartesianGrid strokeDasharray="3 3" stroke="var(--color-border)" />
          <XAxis dataKey="x" tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" label={xAxisLabel} tickFormatter={xTickFormatter} />
          <YAxis tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
          <Tooltip formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} cursor={false} />
          {seriesKeys.length > 1 && <Legend />}
          {seriesKeys.map((k, i) => (
            <Bar key={k} isAnimationActive={false} dataKey={`values[${i}]`} name={k} fill={CHART_COLORS[i % CHART_COLORS.length]} radius={config.stacked ? undefined : [3, 3, 0, 0]} stackId={config.stacked ? 'stack' : undefined} />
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
          <XAxis dataKey="x" tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" label={xAxisLabel} tickFormatter={xTickFormatter} />
          <YAxis tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
          <Tooltip formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} />
          {seriesKeys.length > 1 && <Legend />}
          {seriesKeys.map((k, i) => (
            <Line key={k} isAnimationActive={false} type="monotone" dataKey={`values[${i}]`} name={k} stroke={CHART_COLORS[i % CHART_COLORS.length]} dot={isRate} strokeWidth={2} />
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
        <XAxis dataKey="x" tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" label={xAxisLabel} tickFormatter={xTickFormatter} />
        <YAxis tick={{ fontSize: 11, fill: 'var(--color-text)' }} stroke="var(--color-border)" allowDecimals={isRate} label={yAxisLabel} tickFormatter={yTickFormatter} />
        <Tooltip formatter={tooltipFormatter} labelFormatter={tooltipLabelFormatter} contentStyle={tooltipStyle} />
        {seriesKeys.length > 1 && <Legend />}
        {seriesKeys.map((k, i) => (
          <Area
            key={k}
            isAnimationActive={false}
            type="monotone"
            dataKey={`values[${i}]`} name={k}
            stroke={CHART_COLORS[i % CHART_COLORS.length]}
            fill={CHART_COLORS[i % CHART_COLORS.length] + '33'}
            strokeWidth={2}
            dot={isRate}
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
  && prev.rateUnit === next.rateUnit
  && prev.rows === next.rows
  && prev.revision === next.revision
  && prev.report === next.report
  && prev.getColumnPaths === next.getColumnPaths
  && prev.resolveColumnPath === next.resolveColumnPath);

// ── Main page ─────────────────────────────────────────────────────────────────

export function ReportChart({ config, state }: { config: ChartConfig; state: UseAppStateReturn }) {
  const rows = state.getRows(config.table);
  const { data, seriesKeys, rateUnit } = useMemo(
    () => buildPlotData(config, rows, state.resolveColumnPath, { getColumnPaths: state.getColumnPaths }),
    [rows, config, state.resolveColumnPath, state.getColumnPaths, state.revision],
  );

  return <ChartRenderer config={config} data={data} seriesKeys={seriesKeys} rateUnit={rateUnit} revision={state.revision}
    rows={rows} resolveColumnPath={state.resolveColumnPath} getColumnPaths={state.getColumnPaths} report />;
}

export const ChartSheetPage: React.FC<{ state: UseAppStateReturn }> = ({ state }) => {
  const { chartId } = useParams<{ bookId?: string; chartId: string }>();
  const chartSheet = chartId ? state.getChartSheet(chartId) : undefined;
  const [isNarrowScreen, setIsNarrowScreen] = useState(() => window.matchMedia('(max-width: 600px)').matches);

  const [charts, setCharts] = useState<ChartConfig[]>(() => chartSheet?.charts ?? []);
  const [layout, setLayout] = useState<ChartLayoutItem[]>(() => chartSheet?.layout ?? []);
  const [editingChart, setEditingChart] = useState<ChartConfig | null>(null);
  const [isNewChart, setIsNewChart] = useState(false);
  const [filterValues, setFilterValues] = useState<Record<string, Record<string, string[]>>>(() => {
    const init: Record<string, Record<string, string[]>> = {};
    for (const c of (chartSheet?.charts ?? [])) {
      if (c.filterValue && c.filterColumn) init[c.id] = { [c.filterColumn]: [c.filterValue] };
    }
    return init;
  });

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
      setFilterValues(() => {
        const init: Record<string, Record<string, string[]>> = {};
        for (const c of chartSheet.charts) {
          if (c.filterValue && c.filterColumn) init[c.id] = { [c.filterColumn]: [c.filterValue] };
        }
        return init;
      });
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
    const firstTable = state.tableIds[0] ?? '';
    const schema = state.getSchema(firstTable);
    const cols = schema?.columns ?? [];
    setEditingChart({
      id: crypto.randomUUID(),
      title: 'New Chart',
      type: 'bar',
      table: firstTable,
      xColumn: cols[0]?.name ?? '',
      yColumn: cols.find(c => c.type === 'integer' || c.type === 'decimal')?.name ?? '',
      aggregate: 'sum',
      tableRows: [],
      tableColumns: [],
    });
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
      distinct: Record<string, string[]>;
    }>();
    for (const chart of charts) {
      const rows = state.getRows(chart.table);
      const chartFilterVals = filterValues[chart.id] ?? {};
      const effectiveFilters = chart.filters?.filter(f => f.column).length
        ? chart.filters!
        : (chart.filterColumn ? [{ column: chart.filterColumn }] : []);
      const activeFilters = effectiveFilters
        .filter(f => f.column)
        .map(f => ({ column: f.column, values: chartFilterVals[f.column] ?? [] }));
      const filteredRows = applyChartFilter(rows, activeFilters, state.resolveColumnPath, chart.table);
      const { data, seriesKeys, rateUnit } = buildPlotData(chart, filteredRows, state.resolveColumnPath, {
        allRows: rows, getColumnPaths: state.getColumnPaths,
      });
      const distinct: Record<string, string[]> = {};
      for (const filter of effectiveFilters) {
        if (!filter.column || distinct[filter.column]) continue;
        distinct[filter.column] = [...new Set(
          rows.map(row => applyColumnExpression(state.resolveColumnPath(chart.table, row, stripFeature(filter.column)), filter.column).trim()).filter(v => !!v)
        )].sort((a, b) => dimSortKey(a, filter.column).localeCompare(dimSortKey(b, filter.column)));
      }
      result.set(chart.id, { filteredRows, data, seriesKeys, rateUnit, distinct });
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
              const { filteredRows, data, seriesKeys, rateUnit, distinct } = chartData.get(chart.id)!;
              const effectiveFilters = chart.filters?.filter(f => f.column).length
                ? chart.filters!
                : (chart.filterColumn ? [{ column: chart.filterColumn }] : []);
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
                    {effectiveFilters.filter(f => f.column).length > 0 && (() => {
                      const colPaths = state.getColumnPaths(chart.table);
                      const chartFilterVals2 = filterValues[chart.id] ?? {};
                      return (
                        <div
                          className="chart-controls"
                          style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}
                        >
                          {effectiveFilters.filter(f => f.column).map(f => {
                            const fullLabel = formatColumnExpression(f.column, colPaths);
                            const colLabel = fullLabel.includes(' → ') ? fullLabel.split(' → ').pop()! : fullLabel;
                            const curVals = chartFilterVals2[f.column] ?? [];
                            const distinctValues = distinct[f.column] ?? [];
                            return (
                              <Select
                                key={f.column}
                                styles={dialogSelectStyles}
                                isMulti
                                value={curVals.map(v => ({ value: v, label: v }))}
                                options={distinctValues.map(v => ({ value: v, label: v }))}
                                onChange={opts => setFilterValues(prev => ({
                                  ...prev,
                                  [chart.id]: { ...(prev[chart.id] ?? {}), [f.column]: opts.map(o => o.value) },
                                }))}
                                placeholder={colLabel}
                                isClearable
                                menuPortalTarget={document.body}
                                menuPlacement="auto"
                              />
                            );
                          })}
                        </div>
                      );
                    })()}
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
