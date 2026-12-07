import { useCallback, useId, useRef, useState } from 'react';
import type { FC } from 'react';
import Select from 'react-select';
import { formatChartRateSpan, getChartRollingWindow, getChartYTransform, getRateXAxisKind, hasChartAxes } from './chartData';
import { getChartRangeKind, getSavedChartFilters } from './chartFilters';
import { ChartRateConfig, type ChartRateMode } from './ChartRateConfig';
import { ColumnExpressionSelect } from './ColumnExpressionSelect';
import { dialogSelectStyles } from './selectStyles';
import type { AggregateFunc, ChartConfig, ChartFilterConfig, ChartFilterType, ChartType } from './types';

const FORMAT_HINT_ROWS: { tpl: string; desc: string }[] = [
  { tpl: '{value}',        desc: 'Raw number' },
  { tpl: '{value:.2f}',    desc: '2 decimal places  →  3.14' },
  { tpl: '{value:,.2f}',   desc: 'Thousands + 2 decimals  →  1,234.56' },
  { tpl: '{value:,}',      desc: 'Thousands separator  →  1,235' },
  { tpl: '{value:.2%}',    desc: 'Percentage  →  12.35%' },
  { tpl: '{value:.2s}',    desc: 'SI prefix  →  1.23k / 4.56M' },
  { tpl: '{value} km',     desc: 'Append a unit' },
  { tpl: '${value:,.2f}',  desc: 'Currency  →  $1,234.56' },
];

const FormatHint: FC = () => {
  const [open, setOpen] = useState(false);
  return (
    <div style={{ fontSize: 11, color: 'var(--color-text-muted)' }}>
      <button
        type="button"
        aria-expanded={open}
        onClick={() => setOpen(o => !o)}
        style={{ background: 'none', border: 'none', padding: 0, cursor: 'pointer', color: 'var(--color-text-muted)', fontSize: 11, textDecoration: 'underline dotted' }}
      >
        {open ? 'Hide examples' : 'Show format examples'}
      </button>
      {open && (
        <table style={{ marginTop: 6, borderCollapse: 'collapse', width: '100%' }}>
          <tbody>
            {FORMAT_HINT_ROWS.map(r => (
              <tr key={r.tpl}>
                <td style={{ fontFamily: 'monospace', paddingRight: 12, paddingBottom: 2, whiteSpace: 'nowrap' }}>{r.tpl}</td>
                <td style={{ paddingBottom: 2, color: 'var(--color-text-muted)' }}>{r.desc}</td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </div>
  );
};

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
      <div key={index} className="chart-config-dimension">
        <div className="chart-config-dimension-column">
          <ColumnExpressionSelect
            columns={colPaths}
            value={dim}
            label={'Dimension ' + (index + 1)}
            onChange={expression => onChange(dims.map((value, position) => position === index ? expression : value), sorts)}
          />
        </div>
        <div>
          <Select
            styles={dialogSelectStyles}
            aria-label={'Sort dimension ' + (index + 1)}
            isSearchable={false}
            value={DIM_SORT_OPTIONS.find(option => option.value === (sorts[index] ?? 'none'))}
            options={DIM_SORT_OPTIONS}
            onChange={option => onChange(dims, dims.map((_, position) => position === index ? (option?.value ?? 'none') as 'asc' | 'desc' | 'none' : sorts[position] ?? 'none'))}
            menuPortalTarget={document.body}
            menuPlacement="auto"
          />
        </div>
        <button
          type="button"
          className="btn-secondary btn-sm chart-config-dimension-remove"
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
];

const FILTER_TYPE_OPTIONS: { value: ChartFilterType; label: string }[] = [
  { value: 'multi', label: 'Multi-select' },
  { value: 'single', label: 'Single select' },
  { value: 'range', label: 'Range' },
];

export const ChartConfigModal: FC<{
  config: ChartConfig;
  isNew: boolean;
  tableIds: string[];
  getColumnPaths: (tableId: string) => { path: string; label: string; type?: string }[];
  onSave: (config: ChartConfig) => void;
  onClose: () => void;
}> = ({ config, isNew, tableIds, getColumnPaths, onSave, onClose }) => {
  const id = useId();
  const [draft, setDraft] = useState<ChartConfig>(() => ({
    ...config,
    filters: getSavedChartFilters(config),
    filterColumn: undefined,
  }));
  const [configuringRate, setConfiguringRate] = useState<ChartRateMode>();
  const [awaitingRateX, setAwaitingRateX] = useState<ChartRateMode>();
  const xColumnRef = useRef<HTMLDivElement>(null);
  const allPaths = getColumnPaths(draft.table);
  const valuePaths = allPaths.filter(path => path.type !== 'reference' && path.type !== 'image' && path.type !== 'bool');

  const isTableType = draft.type === 'table';
  const hasAxes = hasChartAxes(draft.type);
  const isLegacyStacked = (draft.type as string) === 'area-stacked';
  const canStack = draft.type === 'bar' || draft.type === 'area' || isLegacyStacked;
  const canGroup = canStack || draft.type === 'line';
  const yTransform = hasAxes ? getChartYTransform(draft) : 'value';
  const isRate = yTransform === 'rate';
  const isRolling = yTransform === 'rolling';
  const usesRateAxis = isRate || isRolling;
  const legacyRolling = isRolling && draft.yTransform === 'rate';
  const rollingWindow = getChartRollingWindow(draft);
  const aggregateOption = isRolling ? ROLLING_OPTION : isRate ? RATE_OPTION
    : yTransform === 'cumulative'
      ? CUMULATIVE_OPTIONS.find(option => option.aggregate === draft.aggregate)
        ?? { aggregate: draft.aggregate, transform: 'cumulative' as const, label: 'Legacy cumulative aggregation' }
      : AGGREGATE_OPTIONS.find(option => option.aggregate === draft.aggregate);
  const rateXAxisKind = hasAxes ? getRateXAxisKind(draft.xColumn, allPaths, draft.groupBy) : undefined;
  const invalidRate = usesRateAxis && !rateXAxisKind;
  const rateAggregateLabel = draft.rateSource === 'cumulative-sum' ? 'Cumulative sum'
    : RATE_AGGREGATE_OPTIONS.find(option => option.value === draft.aggregate)?.label;
  const needsYCol = (isRolling && !legacyRolling)
    || (draft.aggregate !== 'count' && (draft.aggregate !== 'none' || usesRateAxis));
  const showValueFormat = usesRateAxis || (needsYCol && !!draft.yColumn);
  const xColumnLabel = hasAxes ? 'X column' : 'Slice column';
  const yColumnLabel = hasAxes ? 'Y column' : 'Value column';
  const canSave = (isTableType
    ? !!draft.tableRows?.length && draft.tableRows.every(Boolean) && (draft.tableColumns ?? []).every(Boolean)
    : !!draft.xColumn) && (!needsYCol || !!draft.yColumn) && !invalidRate && (!isRolling || !!rollingWindow);

  const set = <K extends keyof ChartConfig>(key: K, val: ChartConfig[K]) =>
    setDraft(d => ({ ...d, [key]: val }));

  const changeFilter = (index: number, changes: Partial<ChartFilterConfig>) => {
    setDraft(d => ({ ...d, filters: d.filters?.map((filter, i) => {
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

  return (
    <div
      className="app-dialog-overlay chart-config-overlay"
      onMouseDown={e => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div className="app-dialog chart-config-dialog" role="dialog" aria-modal="true" aria-labelledby={id + '-title'}>
        <header className="chart-config-header">
          <h2 id={id + '-title'} className="app-dialog-title">{isNew ? 'Add Chart' : 'Edit Chart'}</h2>
          <button type="button" onClick={onClose} className="app-dialog-close" aria-label="Close">×</button>
        </header>
        <div className="chart-config-body">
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
                  if (!(isLegacyStacked && type === 'area')) set('type', type);
                }}
                menuPortalTarget={document.body}
                menuPlacement="auto"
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
                onChange={opt => setDraft(d => ({ ...d, table: opt?.value ?? '', xColumn: '', yColumn: '', groupBy: undefined, tableRows: [], tableColumns: [], tableRowDimSort: [], tableColDimSort: [], filters: [], filterColumn: undefined }))}
                menuPortalTarget={document.body}
                menuPlacement="auto"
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
              <div className="chart-config-field">
                <label className="app-dialog-label" htmlFor={id + '-total-position'}>Total &amp; subtotal position</label>
                <Select
                  inputId={id + '-total-position'}
                  styles={dialogSelectStyles}
                  isSearchable={false}
                  value={TOTAL_POSITION_OPTIONS.find(o => o.value === (draft.tableTotalPosition ?? 'end')) ?? null}
                  options={TOTAL_POSITION_OPTIONS}
                  onChange={opt => set('tableTotalPosition', (opt?.value ?? 'end') as 'start' | 'end')}
                  menuPortalTarget={document.body}
                  menuPlacement="auto"
                />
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
                  options={hasAxes ? AGGREGATE_GROUPS : AGGREGATE_OPTIONS}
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
                  menuPortalTarget={document.body}
                  menuPlacement="auto"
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
                </div>
              )}
            </div>
            {hasAxes && (invalidRate || awaitingRateX) && (
              <p className="chart-config-hint" id={id + '-aggregate-hint'}>
                Choose a numeric X column or set a date column to Raw value, Year, or Year-Month.
                Week of year and Day of year also work when grouped by Year of the same date column.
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
                <label className="app-dialog-label" htmlFor={id + '-format'}>Value display format</label>
                <input
                  id={id + '-format'}
                  className="app-dialog-input chart-config-format-input"
                  value={draft.valueFormat ?? ''}
                  onChange={e => set('valueFormat', e.target.value || undefined)}
                  placeholder="e.g. {value:,.2f} or ${value:,.0f}"
                />
                <FormatHint />
              </div>
            )}
          </section>
          {canGroup && (
            <section className="chart-config-section" aria-labelledby={id + '-series'}>
              <h3 id={id + '-series'}>Series</h3>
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
          <section className="chart-config-section" aria-labelledby={id + '-filters'}>
            <div className="chart-config-filters-header">
              <h3 id={id + '-filters'}>Filters <span className="chart-config-optional">(optional)</span></h3>
              <button
                type="button"
                className="btn-secondary btn-sm"
                onClick={() => setDraft(d => ({ ...d, filters: [...(d.filters ?? []), { column: '' }] }))}
              >+ Add filter</button>
            </div>
            {(draft.filters ?? []).map((f, i) => (
              <div key={i} className="chart-config-filter">
                <div className="chart-config-pair">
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
                      isOptionDisabled={option => option.value === 'range' && !getChartRangeKind(f.column, allPaths)}
                      value={FILTER_TYPE_OPTIONS.find(option => option.value ===
                        (f.type === 'range' && !getChartRangeKind(f.column, allPaths) ? 'multi' : f.type ?? 'multi'))}
                      onChange={option => { if (option) changeFilter(i, { type: option.value }); }}
                      menuPortalTarget={document.body}
                      menuPlacement="auto"
                    />
                  </div>
                </div>
                <button
                  type="button"
                  className="app-dialog-close"
                  aria-label={'Remove filter ' + (i + 1)}
                  onClick={() => setDraft(d => ({ ...d, filters: (d.filters ?? []).filter((_, j) => j !== i) }))}
                >×</button>
              </div>
            ))}
          </section>
        </div>
        <footer className="chart-config-footer">
          <button type="button" className="btn-secondary" onClick={onClose}>Cancel</button>
          <button type="button" className="btn-primary" onClick={() => onSave(draft)} disabled={!canSave}>
            {isNew ? 'Add Chart' : 'Save'}
          </button>
        </footer>
      </div>
      {configuringRate && (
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
      )}
    </div>
  );
};
