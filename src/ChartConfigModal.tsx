import { useCallback, useId, useRef, useState } from 'react';
import type { FC } from 'react';
import { encodeReportChart } from '../shared/reportChart';
import Select from './Select';
import FormatField from './FormatField';
import { showPivotTotalRow, dimSortKey, formatChartRateSpan, getChartRollingWindow, getChartYTransform, getRateXAxisKind, hasChartAxes } from './chartData';
import { chartRangeBounds, getChartFilters, getChartFilterValues, getChartRangeKind, getSavedChartFilters } from './chartFilters';
import { ChartFilterControl } from './ChartFilterControl';
import { ReportChartAppearance } from './ReportChartAppearance';
import { useSheetRows } from './useSheetRows';
import type { UseAppStateReturn } from './useAppState';
import { ChartRateConfig, type ChartRateMode } from './ChartRateConfig';
import { ColumnExpressionSelect } from './ColumnExpressionSelect';
import { getColumnFormatPresets } from './columnDisplayFormat';
import { chartFormatForEditing, previewChartValueFormat } from './chartFormat';
import { dialogSelectStyles } from './selectStyles';
import type { AggregateFunc, ChartConfig, ChartFilterConfig, ChartFilterType, ChartType } from './types';

const CHART_TYPE_OPTIONS = [
  { value: 'bar', label: 'Bar' },
  { value: 'line', label: 'Line' },
  { value: 'area', label: 'Area' },
  { value: 'pie', label: 'Pie' },
  { value: 'scatter', label: 'Scatter' },
  { value: 'table', label: 'Table' },
];

type AggregateOption = {
  aggregate: AggregateFunc;
  transform: 'value' | 'cumulative';
  label: string;
};

const AGGREGATE_LABELS = [
  { aggregate: 'count', label: 'Count' },
  { aggregate: 'sum', label: 'Sum' },
  { aggregate: 'avg', label: 'Average' },
  { aggregate: 'min', label: 'Min' },
  { aggregate: 'max', label: 'Max' },
  { aggregate: 'none', label: 'None (raw)' },
] as const;

const AGGREGATE_OPTIONS: AggregateOption[] = AGGREGATE_LABELS.map(({ aggregate, label }) =>
  ({ aggregate, transform: 'value', label }));
const PIVOT_AGGREGATE_OPTIONS: AggregateOption[] = [
  AGGREGATE_OPTIONS[0],
  { aggregate: 'countDistinct', transform: 'value', label: 'Count distinct' },
  ...AGGREGATE_OPTIONS.slice(1),
];
const CUMULATIVE_OPTIONS: AggregateOption[] = [
  { aggregate: 'count', transform: 'cumulative', label: 'Cumulative count' },
  { aggregate: 'sum', transform: 'cumulative', label: 'Cumulative sum' },
];
const RATE_OPTION = { transform: 'rate', label: 'Rate of change' } as const;
const ROLLING_OPTION = { transform: 'rolling', label: 'Rolling average' } as const;
const AGGREGATE_GROUPS = [
  { label: 'Per-X values', options: AGGREGATE_OPTIONS },
  {
    label: 'Cumulative totals',
    options: CUMULATIVE_OPTIONS,
  },
  {
    label: 'Rates',
    options: [RATE_OPTION, ROLLING_OPTION],
  },
];
const RATE_AGGREGATE_OPTIONS = AGGREGATE_LABELS.map(({ aggregate, label }) => ({ value: aggregate, label }));

const LEGEND_ORDER_OPTIONS = [
  { value: '', label: 'A–Z' },
  { value: 'desc', label: 'Z–A' },
  { value: 'plot', label: 'Plot order' },
  { value: 'reverse', label: 'Reverse plot order' },
] as const;

const DIM_SORT_OPTIONS = [
  { value: 'none', label: 'None' },
  { value: 'asc', label: '↓ Ascending' },
  { value: 'desc', label: '↑ Descending' },
];

const DimConfigGrid: FC<{
  dims: string[];
  sorts: ('asc' | 'desc' | 'none')[];
  colPaths: { path: string; label: string; type?: string }[];
  onChange: (dims: string[], sorts: ('asc' | 'desc' | 'none')[]) => void;
}> = ({ dims, sorts, colPaths, onChange }) => (
  <div className="chart-config-dimensions">
    {dims.map((dim, index) => (
      <div key={index} className="chart-config-dimension" role="group" aria-label={`Dimension ${index + 1}`}>
        <div className="chart-config-field">
          <div className="app-dialog-label">Column</div>
          <ColumnExpressionSelect
            columns={colPaths}
            value={dim}
            label={'Dimension ' + (index + 1)}
            onChange={expression => onChange(dims.map((value, position) => position === index ? expression : value), sorts)}
          />
        </div>
        <div className="chart-config-field">
          <div className="app-dialog-label">Sort</div>
          <Select
            styles={dialogSelectStyles}
            aria-label={'Sort dimension ' + (index + 1)}
            isSearchable={false}
            value={DIM_SORT_OPTIONS.find(option => option.value === (sorts[index] ?? 'none'))}
            options={DIM_SORT_OPTIONS}
            onChange={option => onChange(dims, dims.map((_, position) => position === index ? (option?.value ?? 'none') as 'asc' | 'desc' | 'none' : sorts[position] ?? 'none'))}
          />
        </div>
        <button
          type="button"
          className="btn-secondary btn-sm chart-config-remove"
          aria-label={'Remove dimension ' + (index + 1)}
          onClick={() => onChange(dims.filter((_, position) => position !== index), dims.flatMap((_, position) => position === index ? [] : [sorts[position] ?? 'none']))}
        >×</button>
      </div>
    ))}
    <button
      type="button"
      className="btn-secondary btn-sm chart-config-dimension-add"
      onClick={() => onChange([...dims, ''], [...dims.map((_, index) => sorts[index] ?? 'none'), 'none'])}
      disabled={colPaths.length === 0}
    >+ Add</button>
  </div>
);

const TOTAL_POSITION_OPTIONS = [
  { value: 'start', label: 'At start' },
  { value: 'end', label: 'At end' },
  { value: 'none', label: 'None' },
] as const;

const FILTER_TYPE_OPTIONS: { value: ChartFilterType; label: string }[] = [
  { value: 'multi', label: 'Multi-select' },
  { value: 'single', label: 'Single select' },
  { value: 'range', label: 'Range' },
];

type ChartConfigFieldsProps = {
  config: ChartConfig;
  tableIds: string[];
  getColumnPaths: (tableId: string) => { path: string; label: string; type?: string }[];
};

type ChartConfigModalProps = ChartConfigFieldsProps & {
  isNew: boolean;
  onSave: (config: ChartConfig) => void;
  onClose: () => void;
};

type ReportChartConfigProps = ChartConfigFieldsProps & {
  reportState: UseAppStateReturn;
  value: string;
  onChange: (value: string) => void;
};

function chartDraft(config: ChartConfig): ChartConfig {
  return { ...config, filters: getSavedChartFilters(config), filterColumn: undefined };
}

function chartValidation(draft: ChartConfig, paths: ReturnType<ChartConfigFieldsProps['getColumnPaths']>, report: boolean) {
  const isTableType = draft.type === 'table';
  const hasAxes = hasChartAxes(draft.type);
  const yTransform = hasAxes ? getChartYTransform(draft) : 'value';
  const isRolling = yTransform === 'rolling';
  const usesRateAxis = yTransform === 'rate' || isRolling;
  const rollingWindow = getChartRollingWindow(draft);
  const rateXAxisKind = hasAxes ? getRateXAxisKind(draft.xColumn, paths, draft.groupBy) : undefined;
  const invalidRate = usesRateAxis && !rateXAxisKind;
  const needsYCol = (isRolling && draft.yTransform !== 'rate')
    || (draft.aggregate !== 'count' && (draft.aggregate !== 'none' || usesRateAxis));
  const showComparison = isTableType && !!draft.tableColumns?.[0];
  const reportFilters = report ? getChartFilters(draft, paths) : [];
  const validReportRanges = reportFilters.every(filter => {
    const value = draft.reportFilters?.[filter.key];
    return filter.type !== 'range' || !value || 'values' in value || !!chartRangeBounds(value, filter.kind);
  });
  const completeFilters = !report || (draft.filters ?? []).every(filter => !!filter.column);
  const canSave = validReportRanges && completeFilters && (isTableType
    ? !!draft.tableRows?.length && draft.tableRows.every(Boolean) && (draft.tableColumns ?? []).every(Boolean)
    : !!draft.xColumn) && (!needsYCol || !!draft.yColumn) && !invalidRate && (!isRolling || !!rollingWindow);
  const saveable = canSave ? {
    ...draft,
    tablePercentChange: showComparison ? draft.tablePercentChange : undefined,
    tableCumulativePercent: isTableType ? draft.tableCumulativePercent : undefined,
  } : undefined;
  return {
    isTableType, hasAxes, yTransform, isRolling, usesRateAxis, rollingWindow, rateXAxisKind, invalidRate,
    needsYCol, showComparison, reportFilters, saveable,
  };
}

export function ChartConfigModal(props: ChartConfigModalProps) {
  return <ChartConfigEditor {...props} />;
}

export function ReportChartConfig(props: ReportChartConfigProps) {
  return <ChartConfigEditor {...props} />;
}

function ChartConfigEditor(props: ChartConfigModalProps | ReportChartConfigProps) {
  const { config, tableIds, getColumnPaths } = props;
  const inline = 'reportState' in props ? props : undefined;
  const modal = 'onSave' in props ? props : undefined;
  const reportState = inline?.reportState;
  const id = useId();
  const source = inline?.value;
  const [edit, setEdit] = useState<{ source?: string; published?: string; draft: ChartConfig }>(
    () => ({ source, draft: chartDraft(config) }),
  );
  let draft = edit.draft;
  if (source !== edit.source) {
    if (source !== edit.published) draft = chartDraft(config);
    setEdit({ source, draft });
  }
  const [configuringRate, setConfiguringRate] = useState<ChartRateMode>();
  const [awaitingRateX, setAwaitingRateX] = useState<ChartRateMode>();
  const xColumnRef = useRef<HTMLDivElement>(null);
  const allPaths = getColumnPaths(draft.table);
  const valuePaths = allPaths.filter(path => path.type !== 'image'
    && (draft.aggregate === 'countDistinct' || (path.type !== 'reference' && path.type !== 'bool')));

  const {
    isTableType, hasAxes, yTransform, isRolling, usesRateAxis, rollingWindow, rateXAxisKind, invalidRate,
    needsYCol, showComparison, reportFilters, saveable,
  } = chartValidation(draft, allPaths, !!reportState);
  const filterRows = useSheetRows(reportState, reportFilters.length && tableIds.includes(draft.table) ? [draft.table] : []);
  const filterStatus = reportState && reportFilters.length > 0 && (
    filterRows.error ? <p role="alert">{filterRows.error} <button type="button" className="btn-secondary btn-sm" onClick={filterRows.retry}>Retry</button></p>
      : !reportState.bookReady || filterRows.loading ? <p role="status">Loading filter values…</p>
      : !tableIds.includes(draft.table) ? <p role="status">Table data is unavailable.</p>
      : null
  );
  const isLegacyStacked = (draft.type as string) === 'area-stacked';
  const canStack = draft.type === 'bar' || draft.type === 'area' || isLegacyStacked;
  const canGroup = canStack || draft.type === 'line';
  const isRate = yTransform === 'rate';
  const legacyRolling = isRolling && draft.yTransform === 'rate';
  const aggregateOptions = isTableType ? PIVOT_AGGREGATE_OPTIONS : AGGREGATE_OPTIONS;
  const aggregateOption = isRolling ? ROLLING_OPTION : isRate ? RATE_OPTION
    : yTransform === 'cumulative'
      ? CUMULATIVE_OPTIONS.find(option => option.aggregate === draft.aggregate)
        ?? { aggregate: draft.aggregate, transform: 'cumulative' as const, label: 'Legacy cumulative aggregation' }
      : aggregateOptions.find(option => option.aggregate === draft.aggregate);
  const rateAggregateLabel = draft.rateSource === 'cumulative-sum' ? 'Cumulative sum'
    : RATE_AGGREGATE_OPTIONS.find(option => option.value === draft.aggregate)?.label;
  const showValueFormat = usesRateAxis || draft.aggregate === 'count' || (needsYCol && !!draft.yColumn);
  const valueFormat = chartFormatForEditing(draft);
  const xColumnLabel = hasAxes ? 'X column' : 'Slice column';
  const yColumnLabel = hasAxes ? 'Y column' : 'Value column';

  const setDraft = (update: ChartConfig | ((previous: ChartConfig) => ChartConfig)) => {
    const next = typeof update === 'function' ? update(draft) : update;
    if (inline && tableIds.includes(next.table)) {
      const { saveable } = chartValidation(next, getColumnPaths(next.table), true);
      if (saveable) {
        const published = encodeReportChart(saveable);
        setEdit({ source, draft: next, published });
        if (published !== source) inline.onChange(published);
        return;
      }
    }
    setEdit(previous => ({ ...previous, draft: next }));
  };

  const set = <K extends keyof ChartConfig>(key: K, val: ChartConfig[K]) =>
    setDraft(d => ({ ...d, [key]: val }));

  const pruneReportFilters = (next: ChartConfig): ChartConfig => {
    if (!reportState || !next.reportFilters) return next;
    const keys = new Set(getChartFilters(next, getColumnPaths(next.table)).map(filter => filter.key));
    return { ...next, reportFilters: Object.fromEntries(Object.entries(next.reportFilters).filter(([key]) => keys.has(key))) };
  };

  const changeFilter = (index: number, changes: Partial<ChartFilterConfig>) => {
    setDraft(d => pruneReportFilters({ ...d, filters: d.filters?.map((filter, i) => {
      if (i !== index) return filter;
      const next = { ...filter, ...changes };
      if (next.type === 'range' && !getChartRangeKind(next.column, allPaths)) next.type = 'multi';
      return next;
    }) }));
  };

  const closeRateConfig = useCallback(() => setConfiguringRate(undefined), []);
  const chooseXColumn = () => {
    setAwaitingRateX(configuringRate);
    closeRateConfig();
    requestAnimationFrame(() => xColumnRef.current?.querySelector<HTMLElement>('[role="combobox"]')?.focus());
  };
  const continueRateConfig = (xColumn: string, groupBy: string | undefined) => {
    if (awaitingRateX && hasAxes && getRateXAxisKind(xColumn, allPaths, groupBy)) {
      setAwaitingRateX(undefined);
      setConfiguringRate(awaitingRateX);
    }
  };

  const legendOrder = (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor={id + '-legend-order'}>Legend order</label>
      <Select
        inputId={id + '-legend-order'}
        styles={dialogSelectStyles}
        isSearchable={false}
        options={LEGEND_ORDER_OPTIONS}
        value={LEGEND_ORDER_OPTIONS.find(option => option.value === (draft.legendOrder ?? ''))}
        onChange={option => set('legendOrder', option?.value || undefined)}
      />
    </div>
  );

  const fields = (
    <div className="chart-config-body">
      {!inline && (
        <div className="chart-config-field">
          <label className="app-dialog-label" htmlFor={id + '-chart-title'}>Title</label>
          <input
            id={id + '-chart-title'}
            className="app-dialog-input"
            value={draft.title}
            onChange={e => set('title', e.target.value)}
            placeholder="Chart title"
          />
        </div>
      )}
      <div className="chart-config-pair">
        <div className="chart-config-field">
          <label className="app-dialog-label" htmlFor={id + '-type'}>Type</label>
          <Select
            inputId={id + '-type'}
            styles={dialogSelectStyles}
            isSearchable={false}
            value={CHART_TYPE_OPTIONS.find(o => o.value === (isLegacyStacked ? 'area' : draft.type)) ?? null}
            options={CHART_TYPE_OPTIONS}
            onChange={opt => {
              const type = (opt?.value ?? 'bar') as ChartType;
              if (isLegacyStacked && type === 'area') return;
              setDraft(d => ({ ...d, type,
                aggregate: type !== 'table' && d.aggregate === 'countDistinct' ? 'count' : d.aggregate,
              }));
            }}
          />
        </div>
        <div className="chart-config-field">
          <label className="app-dialog-label" htmlFor={id + '-table'}>Table</label>
          <Select
            inputId={id + '-table'}
            styles={dialogSelectStyles}
            isSearchable={false}
            value={draft.table ? { value: draft.table, label: draft.table } : null}
            options={tableIds.map(table => ({ value: table, label: table }))}
            onChange={opt => setDraft(d => ({ ...d, table: opt?.value ?? '', xColumn: '', yColumn: '', groupBy: undefined, tableRows: [], tableColumns: [], tableRowDimSort: [], tableColDimSort: [], filters: [], filterColumn: undefined, reportFilters: undefined }))}
          />
        </div>
      </div>
      {isTableType ? (
        <section className="chart-config-section" aria-labelledby={id + '-dimensions'}>
          <h3 id={id + '-dimensions'}>Dimensions</h3>
          <div className="chart-config-field" role="group" aria-labelledby={id + '-row-dimensions'}>
            <div className="app-dialog-label" id={id + '-row-dimensions'}>Rows</div>
            <DimConfigGrid
              dims={draft.tableRows ?? []}
              sorts={draft.tableRowDimSort ?? []}
              colPaths={allPaths}
              onChange={(dims, sorts) => setDraft(d => ({ ...d, tableRows: dims, tableRowDimSort: sorts }))}
            />
          </div>
          <div className="chart-config-field" role="group" aria-labelledby={id + '-column-dimensions'}>
            <div className="app-dialog-label" id={id + '-column-dimensions'}>
              Columns <span className="chart-config-optional">(optional)</span>
            </div>
            <DimConfigGrid
              dims={draft.tableColumns ?? []}
              sorts={draft.tableColDimSort ?? []}
              colPaths={allPaths}
              onChange={(dims, sorts) => setDraft(d => ({ ...d, tableColumns: dims, tableColDimSort: sorts }))}
            />
          </div>
          {isTableType && (
            <div className="chart-config-field">
              <label className="chart-config-checkbox">
                <input
                  type="checkbox"
                  checked={draft.tableCumulativePercent ?? false}
                  onChange={e => set('tableCumulativePercent', e.target.checked)}
                />
                Show cumulative %
              </label>
              {draft.tableCumulativePercent && (
                <p className="chart-config-hint">
                  Shows the running percentage down visible rows in each column. Percentages update when rows are sorted.
                </p>
              )}
            </div>
          )}
          {showComparison && (
            <div className="chart-config-field">
              <label className="chart-config-checkbox">
                <input
                  type="checkbox"
                  checked={draft.tablePercentChange ?? false}
                  onChange={e => set('tablePercentChange', e.target.checked)}
                />
                Show % change
              </label>
              {draft.tablePercentChange && (
                <p className="chart-config-hint">
                  Compares each group with the previous one in ascending order of the first column dimension.
                </p>
              )}
            </div>
          )}
          <div className="chart-config-field">
            <label className="app-dialog-label" htmlFor={id + '-total-position'}>Total and subtotal columns</label>
            <Select
              inputId={id + '-total-position'}
              styles={dialogSelectStyles}
              isSearchable={false}
              value={TOTAL_POSITION_OPTIONS.find(o => o.value === (draft.tableTotalPosition ?? 'end')) ?? null}
              options={TOTAL_POSITION_OPTIONS}
              onChange={opt => setDraft(d => ({
                ...d, tableTotalRow: showPivotTotalRow(d), tableTotalPosition: opt?.value ?? 'end',
              }))}
            />
          </div>
          <div className="chart-config-field">
            <label className="chart-config-checkbox">
              <input type="checkbox" checked={showPivotTotalRow(draft)}
                onChange={event => set('tableTotalRow', event.target.checked)} />
              Show total row
            </label>
            {reportState && <p className="chart-config-hint">Includes all rows in the pivot, even when the report limits the rows shown.</p>}
          </div>
        </section>
      ) : (
        <section className="chart-config-section" aria-labelledby={id + '-horizontal'}>
          <h3 id={id + '-horizontal'}>{hasAxes ? 'X axis' : 'Slices'}</h3>
          <div className="chart-config-pair">
            <div className="chart-config-field" ref={xColumnRef}>
              <div className="app-dialog-label">{xColumnLabel}</div>
              <ColumnExpressionSelect
                columns={allPaths}
                value={draft.xColumn}
                label={xColumnLabel}
                onChange={expression => {
                  set('xColumn', expression);
                  continueRateConfig(expression, draft.groupBy);
                }}
              />
            </div>
            {draft.type === 'pie' && legendOrder}
            {hasAxes && (
              <div className="chart-config-field">
                <label className="app-dialog-label" htmlFor={id + '-x-label'}>X axis label <span className="chart-config-optional">(optional)</span></label>
                <input id={id + '-x-label'} className="app-dialog-input" value={draft.xLabel ?? ''} onChange={e => set('xLabel', e.target.value || undefined)} />
              </div>
            )}
          </div>
        </section>
      )}
      <section className="chart-config-section" aria-labelledby={id + '-vertical'}>
        <h3 id={id + '-vertical'}>{hasAxes ? 'Y axis' : 'Values'}</h3>
        <div className="chart-config-pair">
          <div className="chart-config-field">
            <label className="app-dialog-label" htmlFor={id + '-aggregate'}>Aggregate</label>
            <Select
              inputId={id + '-aggregate'}
              aria-errormessage={invalidRate ? id + '-aggregate-hint' : undefined}
              aria-invalid={invalidRate}
              styles={{
                ...dialogSelectStyles,
                singleValue: base => ({ ...dialogSelectStyles.singleValue(base), whiteSpace: 'normal' }),
              }}
              isSearchable={false}
              value={aggregateOption ?? null}
              options={hasAxes ? AGGREGATE_GROUPS : aggregateOptions}
              hideSelectedOptions={false}
              getOptionValue={option => 'aggregate' in option ? `${option.transform}:${option.aggregate}` : option.transform}
              formatOptionLabel={(option, { context }) => !('aggregate' in option) && context === 'menu'
                ? <>{option.label} <span className="chart-config-hint">· Configure…</span></>
                : option.label}
              onChange={option => {
                if (!option) return;
                setAwaitingRateX(undefined);
                if (!('aggregate' in option)) {
                  setConfiguringRate(option.transform);
                  return;
                }
                setDraft(d => ({
                  ...d,
                  aggregate: option.aggregate,
                  ...(hasAxes && {
                    yTransform: option.transform === 'value' ? undefined : option.transform,
                    cumulativeY: undefined,
                  }),
                }));
              }}
            />
          </div>
          {needsYCol && (
            <div className="chart-config-field">
              <div className="app-dialog-label">{yColumnLabel}</div>
              <ColumnExpressionSelect
                columns={valuePaths}
                value={draft.yColumn}
                label={yColumnLabel}
                allowTransformations={false}
                onChange={expression => set('yColumn', expression)}
              />
              {draft.aggregate === 'countDistinct' && (
                <p className="chart-config-hint">Counts each nonblank value once per group and once across the total.</p>
              )}
            </div>
          )}
        </div>
        {hasAxes && (invalidRate || awaitingRateX) && (
          <p className="chart-config-hint" id={id + '-aggregate-hint'}>
            Choose a numeric X column or set a date column to Raw value, Year, or Year-Month.
            Week of year, Day of year, and Month and day also work when grouped by Year of the same date column.
          </p>
        )}
        {yTransform === 'cumulative' && (
          <p className="chart-config-hint">Adds each plotted value to its series’ running total in X axis order.</p>
        )}
        {usesRateAxis && rateXAxisKind && (
          <p className="chart-config-hint">
            {isRolling && !legacyRolling ? 'Total' : rateAggregateLabel} per {formatChartRateSpan(rateXAxisKind, draft.rateXStep)}
            {isRolling && rollingWindow && ` · Window of ${formatChartRateSpan(rateXAxisKind, rollingWindow)}`}
            {isRolling && rollingWindow?.weighting === 'recent' && ' · Recent values weighted more'}
            {isRolling && rollingWindow?.weighting === 'centered' && ' · Centered'}
          </p>
        )}
        {hasAxes && (
          <div className="chart-config-field">
            <label className="app-dialog-label" htmlFor={id + '-y-label'}>Y axis label <span className="chart-config-optional">(optional)</span></label>
            <input id={id + '-y-label'} className="app-dialog-input" value={draft.yLabel ?? ''} onChange={e => set('yLabel', e.target.value || undefined)} />
          </div>
        )}
        {showValueFormat && (
          <div className="chart-config-field">
            <FormatField
              label="Value display format"
              value={valueFormat}
              options={getColumnFormatPresets('decimal')}
              onChange={value => setDraft(d => ({ ...d, valueCalc: undefined, valueFormat: value || undefined }))}
              placeholder="e.g. {value/1000:.2f} kg"
              preview={previewChartValueFormat(valueFormat)}
            />
            <p className="chart-config-hint">Use <code>{'{value/1000:.2f} kg'}</code> to divide by 1,000 and show two decimal places, or <code>{'{value*2}'}</code> to double the displayed value.</p>
          </div>
        )}
      </section>
      {canGroup && (
        <section className="chart-config-section" aria-labelledby={id + '-series'}>
          <h3 id={id + '-series'}>Series</h3>
          <div className="chart-config-pair">
            <div className="chart-config-field">
              <div className="app-dialog-label">Group by <span className="chart-config-optional">(optional)</span></div>
              <ColumnExpressionSelect
                columns={allPaths}
                value={draft.groupBy ?? ''}
                label="Group by"
                placeholder="None"
                onChange={expression => {
                  const groupBy = expression || undefined;
                  set('groupBy', groupBy);
                  continueRateConfig(draft.xColumn, groupBy);
                }}
              />
            </div>
            {draft.groupBy && legendOrder}
          </div>
          {canStack && (
            <label className="chart-config-checkbox">
              <input
                type="checkbox"
                checked={!!draft.stacked || isLegacyStacked}
                onChange={e => {
                  const stacked = e.target.checked || undefined;
                  if (isLegacyStacked) {
                    setDraft(d => ({ ...d, type: 'area', stacked }));
                  } else {
                    set('stacked', stacked);
                  }
                }}
              />
              Stacked
            </label>
          )}
        </section>
      )}
      {reportState && <ReportChartAppearance config={draft} onChange={setDraft} />}
      <section className="chart-config-section" aria-labelledby={id + '-filters'}>
        <div className="chart-config-filters-header">
          <h3 id={id + '-filters'}>{reportState ? 'Fixed filters' : 'Filters'} <span className="chart-config-optional">(optional)</span></h3>
          <button
            type="button"
            className="btn-secondary btn-sm"
            onClick={() => setDraft(d => ({ ...d, filters: [...(d.filters ?? []), { column: '' }] }))}
          >+ Add filter</button>
        </div>
        {reportState && <p className="chart-config-hint">Filters apply before aggregation and are fixed for viewers. Leave a filter empty to include all values.</p>}
        {filterStatus}
        {(draft.filters ?? []).map((f, i) => {
          const rangeKind = getChartRangeKind(f.column, allPaths);
          const type = f.type === 'range' && !rangeKind ? 'multi' : f.type ?? 'multi';
          const filter = reportFilters.find(item => item.expression === f.column && item.type === type);
          const options = reportState && !filterStatus && filter && filter.type !== 'range'
            ? getChartFilterValues(reportState.getRows(draft.table), filter, reportState.resolveColumnPath, draft.table)
              .sort((a, b) => dimSortKey(a, filter.expression).localeCompare(dimSortKey(b, filter.expression)))
            : [];
          return (
            <div key={i} className="chart-config-filter" role="group" aria-label={`Filter ${i + 1}`}>
              <div className="chart-config-field">
                <div className="app-dialog-label">Column</div>
                <ColumnExpressionSelect
                  columns={allPaths}
                  value={f.column}
                  label={'Filter column ' + (i + 1)}
                  onChange={column => changeFilter(i, { column })}
                />
              </div>
              <div className="chart-config-field">
                <label className="app-dialog-label" htmlFor={id + '-filter-type-' + i}>Filter type</label>
                <Select
                  inputId={id + '-filter-type-' + i}
                  aria-label={'Filter type ' + (i + 1)}
                  styles={dialogSelectStyles}
                  isSearchable={false}
                  tabSelectsValue={false}
                  options={FILTER_TYPE_OPTIONS}
                  isOptionDisabled={option => option.value === 'range' && !rangeKind}
                  value={FILTER_TYPE_OPTIONS.find(option => option.value === type)}
                  onChange={option => { if (option) changeFilter(i, { type: option.value }); }}
                />
              </div>
              <button
                type="button"
                className="btn-secondary btn-sm chart-config-remove"
                aria-label={'Remove filter ' + (i + 1)}
                onClick={() => setDraft(d => pruneReportFilters({ ...d, filters: (d.filters ?? []).filter((_, j) => j !== i) }))}
              >×</button>
              {filter && !filterStatus && (
                <div className="chart-config-field chart-config-filter-values">
                  <div className="app-dialog-label">{type === 'range' ? 'Range' : type === 'single' ? 'Value' : 'Values'}</div>
                  <ChartFilterControl
                    key={filter.key}
                    showColumn={false}
                    filter={filter}
                    value={draft.reportFilters?.[filter.key]}
                    options={options}
                    onChange={value => set('reportFilters', { ...draft.reportFilters, [filter.key]: value })}
                  />
                </div>
              )}
            </div>
          );
        })}
      </section>
    </div>
  );
  const rateDialog = (
    configuringRate && (
      <ChartRateConfig
        mode={configuringRate}
        legacyWindow={legacyRolling && !rollingWindow?.weighting}
        aggregate={draft.aggregate}
        aggregateOptions={RATE_AGGREGATE_OPTIONS}
        rollingWindow={configuringRate === 'rolling' ? rollingWindow : undefined}
        rateSource={isRate || legacyRolling ? draft.rateSource
          : yTransform === 'cumulative' && draft.aggregate === 'sum' ? 'cumulative-sum' : undefined}
        rateXAxisKind={rateXAxisKind}
        onClose={closeRateConfig}
        onChooseXColumn={chooseXColumn}
        onApply={settings => {
          setDraft(d => {
            if (settings.mode === 'rate') {
              return {
                ...d, aggregate: settings.aggregate, yTransform: 'rate', rateSource: settings.source,
                rateSmoothing: undefined, rollingWindow: undefined, medianWindow: undefined, cumulativeY: undefined,
              };
            }
            if (legacyRolling && !rollingWindow?.weighting && !settings.window.weighting) {
              return { ...d, rateSmoothing: settings.window };
            }
            return {
              ...d, aggregate: 'sum', yTransform: 'rolling', rollingWindow: settings.window,
              rateSmoothing: undefined, rateSource: undefined, medianWindow: undefined, cumulativeY: undefined,
            };
          });
          closeRateConfig();
        }}
      />
    )
  );
  if (inline) {
    return (
      <div className="chart-config-inline">
        {!tableIds.length ? (
          <p className="chart-config-hint">Add a workbook table to create a chart.</p>
        ) : (!saveable || !tableIds.includes(draft.table)) && (
          <p className="chart-config-hint" role="status">Complete the chart settings to update the report.</p>
        )}
        {fields}
        {rateDialog}
      </div>
    );
  }
  if (!modal) return null;
  return (
    <div className="app-dialog-overlay chart-config-overlay"
      onMouseDown={event => { if (event.target === event.currentTarget) modal.onClose(); }}>
      <div className="app-dialog chart-config-dialog" role="dialog" aria-modal="true" aria-labelledby={id + '-title'}>
        <header className="chart-config-header">
          <h2 id={id + '-title'} className="app-dialog-title">{modal.isNew ? 'Add Chart' : 'Edit Chart'}</h2>
          <button type="button" onClick={modal.onClose} className="app-dialog-close" aria-label="Close">×</button>
        </header>
        {fields}
        <footer className="chart-config-footer">
          <button type="button" className="btn-secondary" onClick={modal.onClose}>Cancel</button>
          <button type="button" className="btn-primary" onClick={() => { if (saveable) modal.onSave(saveable); }} disabled={!saveable}>
            {modal.isNew ? 'Add Chart' : 'Save'}
          </button>
        </footer>
      </div>
      {rateDialog}
    </div>
  );
}
