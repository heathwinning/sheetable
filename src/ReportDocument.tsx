import { metricAggregates } from '../shared/reportTypes';
import { metricValue, reportNumber } from './reportMetric';
import { fsum } from 'd3-array';
import { ChartFilterFields } from './ChartFilterFields';
import FormatField from './FormatField';
import { previewChartValueFormat } from './chartFormat';
import { getColumnFormatPresets, getColumnDisplayFormat } from './columnDisplayFormat';
import { decodeReportChart, encodeReportChart } from '../shared/reportChart';
import { useDialog } from './DialogProvider';
import { ReportChartConfig } from './ChartConfigModal';
import { defaultReportPalette } from '../shared/reportPalettes';
import { ChartDirection, ChartPalette } from './reportChartTheme';
import { newChart } from './newChart';
import { createContext, useContext, useEffect, useMemo, useState } from 'react';
import type { CSSProperties, ReactNode } from 'react';
import { createPortal } from 'react-dom';
import { AutoField, createUsePuck, FieldLabel, fieldsPlugin, Puck, registerOverlayPortal, Render, useGetPuck } from '@puckeditor/core';
import type { ComponentConfig, Config, ConfigParams, Field } from '@puckeditor/core';
import { REPORT_GRID_CHILD_TYPES, reportGridCells } from '../shared/reportGrid';
import type { ReportGridCell, ReportGridLayout } from '../shared/reportGrid';
import { ReportGrid, ReportGridSettings } from './ReportGrid';
import type { ReportBlocks, ReportData, ReportRoot, ReportTableOptions, ReportTableView } from '../shared/reportTypes';
import * as api from './api';
import type { UseAppStateReturn } from './useAppState';
import { useSheetRows } from './useSheetRows';
import { Thumb } from './Thumb';
import { ReportColumnOrder, ReportHeader } from './ReportTableControls';
import { reportTableColumns, reportTableRows, TableContext, useTableView, type ReportColumn } from './reportTableView';
import { ReportChart } from './ChartSheetPage';
import { reportThemes } from './reportTemplates';
import { INTERNAL_ROW_ID } from './types';
import type { ChartConfig, ColumnDef, Row } from './types';
import { columnFormat, columnStyle, reportPaletteOptions } from './reportChartColors';
import '@puckeditor/core/puck.css';
import './ReportDocument.css';

const ReportContext = createContext<{ bookId: string; state: UseAppStateReturn; editorActions?: HTMLElement | null } | null>(null);

function useReport() {
  const report = useContext(ReportContext);
  if (!report) throw new Error('Missing report context');
  return report;
}

function WorkbookImage({ image, alt, className, focus }: { image: string; alt: string; className?: string; focus?: string }) {
  const { bookId } = useReport();
  return <img className={className} src={api.imageUrl(bookId, image)} alt={alt} style={{ objectPosition: focus }} />;
}

function ImageField({ value, onChange, label }: { value: string; onChange: (value: string) => void; label: string }) {
  const { bookId } = useReport();
  const [assets, setAssets] = useState<string[]>([]);
  const [cursor, setCursor] = useState<string>();
  const [browsing, setBrowsing] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');

  async function browse(next?: string) {
    setBusy(true);
    setError('');
    try {
      const result = await api.listReportAssets(bookId, next);
      setAssets(previous => next ? [...previous, ...result.images] : result.images);
      setCursor(result.cursor);
      setBrowsing(true);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Could not load workbook images.');
    } finally {
      setBusy(false);
    }
  }

  async function upload(file?: File) {
    if (!file) return;
    setBusy(true);
    setError('');
    try {
      const { key, uploadUrl } = await api.getUploadUrl(bookId, file.name);
      await api.uploadImage(uploadUrl, file);
      onChange(key);
      setBrowsing(false);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : 'Could not upload the image.');
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="report-image-field">
      <FieldLabel label={label}>
        <input type="file" aria-label={`Upload ${label.toLowerCase()}`}
          accept="image/jpeg,image/png,image/webp,image/gif,image/avif" disabled={busy}
          onChange={event => {
            void upload(event.currentTarget.files?.[0]);
            event.currentTarget.value = '';
          }} />
      </FieldLabel>
      {value && <WorkbookImage image={value} alt={`Selected ${label.toLowerCase()}`} className="report-image-selected" />}
      <div className="report-field-actions">
        <button type="button" disabled={busy} onClick={() => browsing ? setBrowsing(false) : void browse()}>
          {browsing ? 'Close library' : 'Workbook images'}
        </button>
        {value && <button type="button" disabled={busy} onClick={() => onChange('')}>Remove</button>}
      </div>
      {busy && <span role="status">Working…</span>}
      {error && <span role="alert">{error}</span>}
      {browsing && (
        <>
          <div className="report-image-picker">
            {assets.map((asset, index) => (
              <button type="button" key={asset} aria-label={`Choose workbook image ${index + 1}`}
                onClick={() => { onChange(asset); setBrowsing(false); }}>
                <Thumb bookId={bookId} imageKey={asset} />
              </button>
            ))}
          </div>
          {assets.length === 0 && <small>This workbook has no uploaded images yet.</small>}
          {cursor && <button type="button" disabled={busy} onClick={() => void browse(cursor)}>More images</button>}
        </>
      )}
    </div>
  );
}

function workbookCharts(state: UseAppStateReturn) {
  return state.chartSheetIds.flatMap(sheet => (state.getChartSheet(sheet)?.charts ?? [])
    .map(chart => ({
      value: JSON.stringify([sheet, chart.id]),
      label: `${sheet} · ${chart.title || (chart.type === 'table' ? 'Pivot table' : chart.type)}`,
      chart,
    })));
}

function linkedChart(charts: ReturnType<typeof workbookCharts>, key: string) {
  const exact = charts.find(option => option.value === key);
  if (exact) return exact;
  // A renamed sheet can still be resolved if its chart ID is unique.
  const matches = charts.filter(({ chart }) => key.endsWith(`,${JSON.stringify(chart.id)}]`));
  return matches.length === 1 ? matches[0] : undefined;
}

function copyReportChart(chart: ChartConfig): ChartConfig {
  const copy = { ...chart, id: crypto.randomUUID() };
  return (chart.type as string) === 'area-stacked' ? { ...copy, type: 'area', stacked: true } : copy;
}

function newReportChart(state: Parameters<typeof newChart>[0]): ChartConfig {
  const config = newChart(state);
  return { ...config, title: '', aggregate: config.yColumn ? 'sum' : 'count' };
}

function ChartHeadingField({ value, onChange }: { value: string; onChange: (title: string) => void }) {
  const { state } = useReport();
  const { showDialog } = useDialog();
  const getPuck = useGetPuck();
  const selected = useReportPuck(({ selectedItem }) => selectedItem);
  if (selected?.type !== 'Chart') return null;
  const { id, chart: key } = selected.props;
  const charts = workbookCharts(state);
  const local = decodeReportChart(key);
  const current = local ?? linkedChart(charts, key)?.chart;
  const heading = value || current?.title || '';

  async function selectChart(option: string) {
    const target = charts.find(chart => chart.value === option);
    if (!target) return;
    if (key || heading) {
      const answer = await showDialog({
        title: 'Replace report chart?',
        message: `Replace ${heading ? `“${heading}”` : 'this chart'} with a copy of “${target.label}”? This replaces the heading and all chart settings, including filters and row limits. The workspace chart stays unchanged.`,
        buttons: [
          { label: 'Cancel', value: 'cancel', variant: 'secondary' },
          { label: 'Replace chart', value: 'replace', variant: 'danger' },
        ],
      });
      if (answer !== 'replace') return;
    }
    const { dispatch, getSelectorForId, selectedItem } = getPuck();
    const selector = getSelectorForId(id);
    if (!selector || selectedItem?.props.id !== id) return;
    const chart = copyReportChart(target.chart);
    dispatch({ type: 'replace', destinationIndex: selector.index, destinationZone: selector.zone,
      data: { type: 'Chart', props: { id, title: chart.title, chart: encodeReportChart({ ...chart, title: '' }) } } });
  }

  return (
    <div className="report-chart-settings">
      {charts.length > 0 && (
        <section className="report-chart-picker">
          <FieldLabel label="Select workspace chart">
            <select className="app-dialog-select" value="" onChange={event => void selectChart(event.currentTarget.value)}>
              <option value="" disabled>Choose a chart…</option>
              {charts.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}
            </select>
          </FieldLabel>
          <small>Use a copy in this report. Changes here won’t affect the original.</small>
        </section>
      )}
      <FieldLabel label="Heading">
        <AutoField field={{ type: 'text', label: 'Heading', placeholder: current?.title || 'Optional heading' }}
          value={value} onChange={onChange} />
      </FieldLabel>
    </div>
  );
}

function ChartField({ value = '', onChange }: { value: string; onChange: (value: string) => void }) {
  const { state } = useReport();
  const chartId = useReportPuck(({ selectedItem }) => selectedItem?.props.id);
  const chartPalette = useReportPuck(({ appState }) => appState.data.root.props?.chartPalette);
  const chartDirection = useReportPuck(({ appState }) => appState.data.root.props?.chartDirection);
  const { tableIds, getSchema } = state;
  const charts = workbookCharts(state);
  const local = useMemo(() => decodeReportChart(value), [value]);
  const linked = !local && value ? linkedChart(charts, value) : undefined;
  const source = linked?.chart;
  const linkedDraft = useMemo(() => source && copyReportChart(source), [source]);
  const initial = useMemo(() => newReportChart({ tableIds, getSchema }), [tableIds, getSchema]);
  const current = local ?? linkedDraft ?? initial;
  const unavailable = !!value && !local && !linked;

  return (
    <div className="report-chart-settings">
      {unavailable && <small>Chart unavailable. Choose a table or copy a workbook chart.</small>}
      {linked && <small>Editing {linked.label} creates a separate report chart.</small>}
      <ChartPalette.Provider value={chartPalette ?? defaultReportPalette}>
        <ChartDirection.Provider value={chartDirection ?? 'normal'}>
          <ReportChartConfig key={JSON.stringify([chartId, unavailable, tableIds.length > 0])} config={current} value={value} onChange={onChange}
            reportState={state} tableIds={tableIds} getColumnPaths={state.getColumnPaths} />
        </ChartDirection.Provider>
      </ChartPalette.Provider>
    </div>
  );
}

function TableField({ value, onChange }: { value: string; onChange: (value: string) => void }) {
  const { state } = useReport();
  return (
    <FieldLabel label="Workbook table">
      <AutoField field={{ type: 'select', label: 'Workbook table', options: [
        { value: '', label: 'Choose a table' },
        ...(value && !state.tableIds.includes(value) ? [{ value, label: `${value} (missing)` }] : []),
        ...state.tableIds.map(table => ({ value: table, label: table })),
      ] }} value={value} onChange={onChange} />
    </FieldLabel>
  );
}

function numericColumn(column: ColumnDef) {
  return column.showInGrid !== false && ['integer', 'decimal', 'calculated'].includes(column.type);
}

function TableOnlyField({ children }: { children: ReactNode }) {
  const { state } = useReport();
  const selected = useReportPuck(({ selectedItem }) => selectedItem);
  if (selected?.type === 'Chart') {
    const key = selected.props.chart;
    const chart = decodeReportChart(key) ?? linkedChart(workbookCharts(state), key)?.chart;
    if (chart?.type !== 'table') return null;
  }
  return children;
}

const rowLimitField: Field<number | undefined> = {
  type: 'custom', label: 'Row limit',
  render: ({ value, onChange }) => <TableOnlyField>
    <FieldLabel label="Row limit">
      <input className="app-dialog-input" type="number" min={1} step={1} max={Number.MAX_SAFE_INTEGER}
        placeholder="All rows" value={value ?? ''} onChange={({ currentTarget }) => {
          if (currentTarget.validity.valid) onChange(currentTarget.value === '' ? undefined : currentTarget.valueAsNumber);
        }} />
      <small className="chart-config-hint">Applied after filtering and sorting. Clear to show all rows.</small>
    </FieldLabel>
  </TableOnlyField>,
};

const rowNumbersField: Field<boolean | undefined> = {
  type: 'custom', label: 'Show row numbers',
  render: ({ value, onChange }) => <TableOnlyField>
    <label className="report-format-total">
      <input type="checkbox" checked={value ?? false} onChange={event => onChange(event.target.checked)} />
      Show row numbers
    </label>
  </TableOnlyField>,
};

type TableControlProps = ReportTableOptions & { id: string; children: ReactNode };

function ReportTableControls({ id, editing, children, ...options }: TableControlProps & { editing: boolean }) {
  if (!editing) return <TableContext.Provider value={options}>{children}</TableContext.Provider>;
  return <TableEditor id={id} {...options}>{children}</TableEditor>;
}

function TableEditor({ id, children, ...options }: TableControlProps) {
  const getPuck = useGetPuck();
  function update(next: ReportTableView) {
    const { dispatch, getSelectorForId, getItemById } = getPuck();
    const selector = getSelectorForId(id);
    const item = getItemById(id);
    if (!selector || !item) return;
    dispatch({ type: 'replace', destinationIndex: selector.index, destinationZone: selector.zone,
      data: { ...item, props: { ...item.props, view: next } } });
  }
  return <TableContext.Provider value={{ ...options, update, enableControls }}>{children}</TableContext.Provider>;
}

// Let the column handle receive pointer events before stopping the report block drag.
function enableControls(element: HTMLElement | null) {
  if (!element) return;
  const cleanup = registerOverlayPortal(element, { disableDragOnFocus: false });
  const stop = (event: PointerEvent) => event.stopPropagation();
  element.addEventListener('pointerdown', stop);
  return () => {
    element.removeEventListener('pointerdown', stop);
    cleanup?.();
  };
}

const metricLabels = { count: 'Row count', sum: 'Sum', avg: 'Average', min: 'Minimum', max: 'Maximum' };

function MetricTableField({ value }: { value: string }) {
  const getPuck = useGetPuck();
  return <TableField value={value} onChange={table => {
    const { selectedItem, getSelectorForId, dispatch } = getPuck();
    if (selectedItem?.type !== 'Metric') return;
    const selector = getSelectorForId(selectedItem.props.id);
    if (!selector) return;
    dispatch({ type: 'replace', destinationIndex: selector.index, destinationZone: selector.zone,
      data: { type: 'Metric', props: { ...selectedItem.props, table, filtering: {} } } });
  }} />;
}

function MetricColumnField({ value, onChange }: { value: string; onChange: (value: string) => void }) {
  const { state } = useReport();
  const selected = useReportPuck(({ selectedItem }) => selectedItem);
  if (selected?.type !== 'Metric' || selected.props.aggregate === 'count') return null;
  const columns = state.getSchema(selected.props.table)?.columns.filter(numericColumn) ?? [];
  return (
    <FieldLabel label="Numeric column">
      <AutoField field={{ type: 'select', options: [
        { value: '', label: columns.length ? 'Choose a column' : 'No numeric columns' },
        ...(value && !columns.some(c => c.name === value) ? [{ value, label: `${value} (missing)` }] : []),
        ...columns.map(c => ({ value: c.name, label: c.displayName ?? c.name })),
      ] }} value={value} onChange={onChange} />
    </FieldLabel>
  );
}

function MetricFilters({ value, onChange }: {
  value: ReportBlocks['Metric']['filtering'];
  onChange: (value: NonNullable<ReportBlocks['Metric']['filtering']>) => void;
}) {
  const { state } = useReport();
  const selected = useReportPuck(({ selectedItem }) => selectedItem);
  if (selected?.type !== 'Metric' || !selected.props.table) return null;
  return (
    <div className="chart-config-inline">
      <div className="chart-config-body">
        <ChartFilterFields draft={{ ...value, table: selected.props.table }} onChange={changes => onChange({ ...value, ...changes })}
          reportState={state} tableIds={state.tableIds} getColumnPaths={state.getColumnPaths} />
      </div>
    </div>
  );
}

function ReportMetric(props: ReportBlocks['Metric']) {
  const { title, table, aggregate, column } = props;
  const { state } = useReport();
  const result = useSheetRows(state, table ? [table] : []);
  const schema = state.getSchema(table);
  if (result.error) return <p data-report-data="error" role="alert">{result.error} <button type="button" onClick={result.retry}>Retry</button></p>;
  if (result.loading) return <p data-report-data="loading" role="status">Loading {table}…</p>;
  if (!schema) return <p className="report-placeholder">{table ? `Table “${table}” is unavailable.` : 'Choose a workbook table.'}</p>;
  const source = schema.columns.find(c => c.name === column && numericColumn(c));
  if (aggregate !== 'count' && !source) {
    return <p className="report-placeholder">{column ? `Column “${column}” is unavailable.` : 'Choose a numeric column.'}</p>;
  }
  const label = aggregate === 'count' ? table : source?.displayName ?? column;
  return (
    <section className="report-metric">
      <h2>{title || `${metricLabels[aggregate]} · ${label}`}</h2>
      <strong>{metricValue(state, props, source)}</strong>
    </section>
  );
}

function ReportTable({ table, title, showTotalRow, valueScale = 'off', scaleColumn }: ReportBlocks['Table']) {
  const { state } = useReport();
  const result = useSheetRows(state, table ? [table] : []);
  const schema = state.getSchema(table);
  const { view, update, rowLimit, showRowNumbers } = useTableView(table);
  if (result.error) return <p data-report-data="error" role="alert">{result.error} <button type="button" onClick={result.retry}>Retry</button></p>;
  if (result.loading) return <p data-report-data="loading" role="status">Loading {table}…</p>;
  if (!schema) return <p className="report-placeholder">{table ? `Table “${table}” is unavailable.` : 'Choose a workbook table.'}</p>;
  const columns = schema.columns.filter(column => column.showInGrid !== false && column.type !== 'image'
    && !(column.type === 'list' && column.listOf === 'image'));
  const sourceRows = state.getRows(table);
  const generated = columns.map((column): ReportColumn<Row> & { total?: string } => {
    const number = numericColumn(column) ? reportNumber(state, table, column) : undefined;
    let total;
    if (showTotalRow && number && sourceRows.length) {
      const sum = String(fsum(sourceRows, number));
      total = getColumnDisplayFormat(column.type, column.displayFormat)?.(sum) ?? sum;
    }
    return {
      key: column.name, label: column.displayName ?? column.name,
      format: columnFormat(view, column.name,
        numericColumn(column) && (!scaleColumn || column.name === scaleColumn) ? valueScale : undefined),
      display: row => state.resolveColumnPath(table, row, column.name),
      number, total,
    };
  });
  const headers = reportTableColumns(generated, view);
  const rows = reportTableRows(sourceRows, headers, view, rowLimit);
  const cells = headers.map(column => ({ ...column, style: columnStyle(rows, column) }));
  const totalLabel = rows.length < sourceRows.length ? 'Total (all)' : 'Total';
  return (
    <section className="report-table-section">
      {title && <h2>{title}</h2>}
      {(!update && rows.length === 0) || columns.length === 0 ? <p>No rows to display.</p> : (
        <ReportColumnOrder source={table} columns={headers}>
          <table>
            <thead><tr>
              {showRowNumbers && <th className="report-row-number" scope="col" aria-label="Row number">#</th>}
              {headers.map(column => <ReportHeader key={column.key} column={column} rows={sourceRows} source={table} />)}
            </tr></thead>
            <tbody>
              {!rows.length && <tr><td colSpan={columns.length + (showRowNumbers ? 1 : 0)}>No rows to display.</td></tr>}
              {rows.map((row, index) => (
                <tr key={row[INTERNAL_ROW_ID] || index}>
                  {showRowNumbers && <td className="report-row-number">{index + 1}</td>}
                  {cells.map(column => (
                    <td key={column.key} style={column.style(row)}>
                      {column.display(row)}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
            {headers.some(column => column.total !== undefined) && <tfoot><tr>
              {showRowNumbers && <td />}
              {headers.map(({ key, total }, index) => index === 0
                ? <th key={key} scope="row">{totalLabel}{total && ` · ${total}`}</th>
                : <td key={key}>{total}</td>)}
            </tr></tfoot>}
          </table>
        </ReportColumnOrder>
      )}
    </section>
  );
}

function ChartBlock({ chart: key, title }: { chart: string; title: string }) {
  const { state } = useReport();
  const local = useMemo(() => decodeReportChart(key), [key]);
  const chart = local ?? (key ? linkedChart(workbookCharts(state), key)?.chart : undefined);
  const hasTable = chart && state.tableIds.includes(chart.table);
  const result = useSheetRows(state, chart && hasTable ? [chart.table] : []);
  if (result.error) return <p data-report-data="error" role="alert">{result.error} <button type="button" onClick={result.retry}>Retry</button></p>;
  if (result.loading) return <p data-report-data="loading" role="status">Loading chart…</p>;
  if (!chart || !hasTable) return <p className="report-placeholder">{key ? 'Chart data is unavailable.' : 'Choose chart settings or copy a workbook chart.'}</p>;
  const isPivot = chart.type === 'table';
  return (
    <section className={isPivot ? 'report-table-section' : 'report-chart-block'}>
      {(title || chart.title) && <h2>{title || chart.title}</h2>}
      <div className={isPivot ? 'report-pivot' : 'report-chart'}>
        <ReportChart config={chart} state={state} />
      </div>
    </section>
  );
}

function ReportPaper({ children, theme, accent, chartPalette = defaultReportPalette, chartDirection = 'normal', typography, spacing, footer }: {
  children: ReactNode; theme: string; accent: string; chartPalette?: ReportRoot['chartPalette']; chartDirection?: ReportRoot['chartDirection']; typography: string; spacing: string; footer: string;
}) {
  const style = /^#[0-9a-f]{6}$/i.test(accent) ? { '--report-accent': accent } as CSSProperties : undefined;
  return (
    <article className="report-paper" data-theme={theme} data-typography={typography} data-spacing={spacing} style={style}>
      <ChartPalette.Provider value={chartPalette}>
        <ChartDirection.Provider value={chartDirection}>
          <div className="report-content">{children}</div>
        </ChartDirection.Provider>
      </ChartPalette.Provider>
      {footer && <footer className="report-footer">{footer}</footer>}
    </article>
  );
}

type ReportConfig = Config<ConfigParams<ReportBlocks, ReportRoot>>;
const useReportPuck = createUsePuck<ReportConfig>();

function AccentField({ value, onChange }: { value: string; onChange: (value: string) => void }) {
  const theme = useReportPuck(({ appState }) => appState.data.root.props?.theme);
  const baseAccent = reportThemes.find(option => option.value === theme)?.accent ?? reportThemes[0].accent;
  return (
    <div className="report-field-actions">
      <FieldLabel label="Accent colour">
        <input type="color" value={value || baseAccent} onChange={event => onChange(event.target.value)} />
      </FieldLabel>
      {value && <button type="button" onClick={() => onChange('')}>Use theme colour</button>}
    </div>
  );
}

const imageField = (label: string): Field => ({
  type: 'custom', label,
  render: ({ value, onChange }) => <ImageField label={label} value={value ?? ''} onChange={onChange} />,
});

const focus: Field = {
  type: 'select', label: 'Crop focus',
  options: [
    { label: 'Centre', value: 'center' }, { label: 'Top', value: 'top' }, { label: 'Bottom', value: 'bottom' },
    { label: 'Left', value: 'left' }, { label: 'Right', value: 'right' },
  ],
};

function GridLayoutField({ layout, onChange }: { layout: ReportGridLayout; onChange: (value: ReportGridLayout) => void }) {
  const selected = useReportPuck(({ selectedItem }) => selectedItem);
  const props = selected?.type === 'Grid' ? selected.props : undefined;
  const occupied = new Set(reportGridCells.filter(key => props?.[key]?.length));
  return <ReportGridSettings key={props?.id} layout={layout} occupied={occupied} onChange={onChange} />;
}

const emptyReportGridSlots = Object.fromEntries(reportGridCells.map(key => [key, []])) as Record<ReportGridCell, []>;
const gridSlots = Object.fromEntries(reportGridCells.map(key => [
  key, { type: 'slot', allow: [...REPORT_GRID_CHILD_TYPES] },
])) as Record<ReportGridCell, { type: 'slot'; allow: string[] }>;

const grid: ComponentConfig<ReportBlocks['Grid']> = {
  label: 'Grid',
  defaultProps: { ...emptyReportGridSlots, layout: { rows: 2, columns: 2, gap: 16, merges: [] } },
  fields: {
    ...gridSlots,
    layout: { type: 'custom', render: ({ value, onChange }) => <GridLayoutField layout={value} onChange={onChange} /> },
  },
  renderFields: ({ fields }) => <>{fields.layout}</>,
  render: ({ layout, puck, ...slots }) => (
    <ReportGrid layout={layout} editing={puck.isEditing} renderCell={key => {
      const Cell = slots[key];
      return <Cell className="report-grid-slot" minEmptyHeight={72} />;
    }} />
  ),
};

const config: ReportConfig = {
  categories: {
    editorial: { title: 'Page design', components: ['Cover', 'Text', 'Image', 'Callout', 'Grid', 'PageBreak'] },
    workbook: { title: 'Workbook data', components: ['Table', 'Chart', 'Metric'] },
  },
  root: {
    defaultProps: { theme: 'editorial', accent: '', chartPalette: defaultReportPalette, chartDirection: 'normal', typography: 'theme', spacing: 'airy', footer: '' },
    fields: {
      theme: { type: 'select', options: reportThemes, label: 'Theme' },
      accent: {
        type: 'custom', label: 'Accent colour',
        render: ({ value, onChange }) => <AccentField value={value} onChange={onChange} />,
      },
      chartPalette: { type: 'select', label: 'Chart colours', options: reportPaletteOptions },
      chartDirection: { type: 'select', label: 'Chart colour order', options: [{ label: 'Standard', value: 'normal' }, { label: 'Reversed', value: 'reverse' }] },
      typography: {
        type: 'select', label: 'Heading font', options: [
          { label: 'Theme default', value: 'theme' }, { label: 'Serif', value: 'serif' }, { label: 'Sans serif', value: 'sans' },
        ],
      },
      spacing: { type: 'select', label: 'Spacing', options: [{ label: 'Airy', value: 'airy' }, { label: 'Compact', value: 'compact' }] },
      footer: { type: 'text', label: 'Footer' },
    },
    render: ({ children, theme, accent, chartPalette, chartDirection, typography, spacing, footer }) =>
      <ReportPaper theme={theme} accent={accent} chartPalette={chartPalette} chartDirection={chartDirection} typography={typography} spacing={spacing} footer={footer}>{children}</ReportPaper>,
  },
  components: {
    Grid: grid,
    Cover: {
      label: 'Cover',
      defaultProps: { title: 'Report title', subtitle: '', label: '', logo: '', image: '', alt: '', layout: 'editorial', focus: 'center' },
      fields: {
        title: { type: 'text', label: 'Title', contentEditable: true },
        subtitle: { type: 'text', label: 'Subtitle', contentEditable: true },
        label: { type: 'text', label: 'Organisation or edition' },
        layout: {
          type: 'select', label: 'Layout', options: [
            { label: 'Editorial', value: 'editorial' }, { label: 'Photo overlay', value: 'overlay' },
          ],
        },
        logo: imageField('Logo'), image: imageField('Cover photo'),
        alt: { type: 'text', label: 'Photo alt text' }, focus,
      },
      render: ({ title, subtitle, label, logo, image, alt, layout, focus, puck }) => (
        <header className="report-cover" data-layout={layout} data-photo={Boolean(image)}>
          {image && <WorkbookImage className="report-cover-photo" image={image} alt={alt} focus={focus} />}
          {!image && puck.isEditing && layout !== 'overlay' && <div className="report-placeholder">Add a cover photo</div>}
          <div className="report-cover-copy">
            {(logo || label) && (
              <div className="report-cover-brand">
                {logo && <WorkbookImage image={logo} alt={label ? '' : 'Organisation logo'} />}
                {label && <span>{label}</span>}
              </div>
            )}
            <h1>{title}</h1>
            {subtitle && <div className="report-cover-subtitle">{subtitle}</div>}
          </div>
        </header>
      ),
    },
    Text: {
      label: 'Text section',
      defaultProps: { heading: 'Section heading', body: 'Write your report here.', layout: 'wide' },
      fields: {
        heading: { type: 'text', label: 'Heading', contentEditable: true },
        body: { type: 'textarea', label: 'Text', contentEditable: true },
        layout: { type: 'select', label: 'Layout', options: [{ label: 'Stacked', value: 'wide' }, { label: 'Split heading', value: 'split' }] },
      },
      render: ({ heading, body, layout }) => (
        <section className="report-text-section" data-layout={layout}>
          {heading && <h2>{heading}</h2>}
          <div className="report-text">{body}</div>
        </section>
      ),
    },
    Image: {
      label: 'Photo and caption',
      defaultProps: { image: '', alt: '', caption: '', size: 'landscape', focus: 'center' },
      fields: {
        image: imageField('Photo'), alt: { type: 'text', label: 'Alt text' },
        caption: { type: 'text', label: 'Caption' },
        size: {
          type: 'select', label: 'Frame', options: [
            { label: 'Landscape', value: 'landscape' }, { label: 'Square', value: 'square' }, { label: 'Original', value: 'original' },
          ],
        },
        focus,
      },
      render: ({ image, alt, caption, size, focus }) => (
        <figure className="report-figure" data-size={size}>
          {image ? <WorkbookImage image={image} alt={alt} focus={focus} /> : <div className="report-placeholder">Choose a photo</div>}
          {caption && <figcaption>{caption}</figcaption>}
        </figure>
      ),
    },
    Callout: {
      defaultProps: { body: 'Add a finding or a key takeaway.' },
      fields: { body: { type: 'textarea', label: 'Text', contentEditable: true } },
      render: ({ body }) => <aside className="report-callout report-text">{body}</aside>,
    },
    Metric: {
      label: 'Number card',
      defaultProps: { title: '', table: '', aggregate: 'count', column: '' },
      resolveData: (data, { trigger, metadata }) => trigger === 'insert' && !data.props.table
        ? { props: { ...data.props, table: metadata.workbook.tableIds[0] ?? '' } } : data,
      fields: {
        title: { type: 'text', label: 'Heading' },
        table: { type: 'custom', label: 'Workbook table', render: ({ value }) => <MetricTableField value={value} /> },
        aggregate: { type: 'select', label: 'Calculation', options: metricAggregates.map(value => ({ value, label: metricLabels[value] })) },
        column: { type: 'custom', render: ({ value, onChange }) => <MetricColumnField value={value} onChange={onChange} /> },
        valueFormat: {
          type: 'custom',
          render: ({ value = '', onChange }) => (
            <div className="chart-config-inline">
              <div className="chart-config-body">
                <FormatField label="Value display format" value={value} options={getColumnFormatPresets('decimal')}
                  onChange={onChange} preview={previewChartValueFormat(value)} placeholder="e.g. {value/1000:.2f} kg" />
              </div>
            </div>
          ),
        },
        filtering: { type: 'custom', render: ({ value, onChange }) => <MetricFilters value={value} onChange={onChange} /> },
      },
      render: props => <ReportMetric {...props} />,
    },
    Table: {
      label: 'Workbook table',
      defaultProps: { title: '', table: '' },
      fields: {
        title: { type: 'text', label: 'Heading' },
        table: { type: 'custom', label: 'Workbook table', render: ({ value, onChange }) => <TableField value={value} onChange={onChange} /> },
        rowLimit: rowLimitField,
        showRowNumbers: rowNumbersField,
        showTotalRow: {
          type: 'custom', label: 'Show total row',
          render: ({ value, onChange }) => <label className="report-format-total">
            <input type="checkbox" checked={value ?? false} onChange={event => onChange(event.target.checked)} />
            Show total row (sum numeric columns across all rows)
          </label>,
        },
      },
      render: ({ id, puck, view, rowLimit, showRowNumbers, ...props }) =>
        <ReportTableControls id={id} editing={puck.isEditing} view={view} rowLimit={rowLimit} showRowNumbers={showRowNumbers}>
          <ReportTable {...props} />
        </ReportTableControls>,
    },
    Chart: {
      label: 'Report chart',
      defaultProps: { title: '', chart: '' },
      resolveData: (data, { trigger, metadata }) => {
        // Older report charts stored the heading inside the chart as well as on the block.
        if (trigger === 'load') {
          const saved = decodeReportChart(data.props.chart);
          if (saved?.title) return { props: { ...data.props, title: data.props.title || saved.title,
            chart: encodeReportChart({ ...saved, title: '' }) } };
        }
        if (trigger !== 'insert' || data.props.chart) return data;
        const chart = newReportChart(metadata.workbook);
        return chart.xColumn ? { props: { ...data.props, chart: encodeReportChart(chart) } } : data;
      },
      fields: {
        title: { type: 'custom', label: 'Heading', render: ({ value, onChange }) => <ChartHeadingField value={value} onChange={onChange} /> },
        rowLimit: rowLimitField,
        showRowNumbers: rowNumbersField,
        chart: { type: 'custom', label: 'Report chart', render: ({ value, onChange }) => <ChartField value={value} onChange={onChange} /> },
      },
      render: ({ id, puck, view, rowLimit, showRowNumbers, chart, title }) =>
        <ReportTableControls id={id} editing={puck.isEditing} view={view} rowLimit={rowLimit} showRowNumbers={showRowNumbers}>
          <ChartBlock chart={chart} title={title} />
        </ReportTableControls>,
    },
    PageBreak: {
      label: 'Page break',
      defaultProps: {},
      render: ({ puck }) => <div className="report-page-break">{puck.isEditing ? 'Page break' : null}</div>,
    },
  },
};

const mobileSettings = {
  plugin: { current: 'fields' }, leftSideBarVisible: true, mobilePanelExpanded: true,
};

function ReportEditor({ children }: { children: ReactNode }) {
  const { editorActions } = useReport();
  const editableSelection = useReportPuck(({ selectedItem, appState }) => {
    if (!selectedItem || !appState.ui.itemSelector) return null;
    const fields = config.components[selectedItem.type]?.fields;
    return fields && Object.keys(fields).length ? appState.ui.itemSelector : null;
  });
  const open = useReportPuck(({ appState: { ui } }) => ui.leftSideBarVisible && ui.plugin.current === 'fields');
  const dispatch = useReportPuck(state => state.dispatch);

  // Puck issues a fresh selector on each tap, including a second tap on the same block.
  useEffect(() => {
    if (editableSelection && window.matchMedia('(width < 638px)').matches) {
      dispatch({ type: 'setUi', ui: mobileSettings });
    }
  }, [editableSelection, dispatch]);

  return <>
    {children}
    {editorActions && editableSelection && createPortal(
      <button type="button" className="btn-primary btn-sm report-settings-toggle" aria-expanded={open}
        onClick={() => dispatch({ type: 'setUi', ui: open ? { leftSideBarVisible: false } : mobileSettings })}>
        {open ? 'Close settings' : 'Block settings'}
      </button>, editorActions)}
  </>;
}

const editorPlugins = [fieldsPlugin({ label: 'Settings' })];
const editorOverrides = { headerActions: () => <></>, puck: ReportEditor };

export function ReportDocument({ state, bookId, data, editing, editorActions, onChange }: {
  state: UseAppStateReturn;
  bookId: string;
  data: ReportData;
  editing?: boolean;
  editorActions?: HTMLElement | null;
  onChange?: (data: ReportData) => void;
}) {
  return (
    <ReportContext.Provider value={{ state, bookId, editorActions }}>
      {editing ? (
        <Puck config={config} metadata={{ workbook: { tableIds: state.tableIds, getSchema: state.getSchema } }}
          data={data} onChange={onChange} overrides={editorOverrides}
          headerTitle="Report designer" height="100%" plugins={editorPlugins}
          viewports={[{ width: 794, height: 'auto', label: 'A4' }, { width: 390, height: 'auto', label: 'Mobile' }]} />
      ) : <Render config={config} data={data} />}
    </ReportContext.Provider>
  );
}
