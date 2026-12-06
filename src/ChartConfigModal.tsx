import { useId, useState } from 'react';
import type { FC } from 'react';
import Select from 'react-select';
import { getChartYTransform, getRateXAxisKind, hasChartAxes, RATE_TIME_UNITS } from './chartData';
import { ColumnExpressionSelect } from './ColumnExpressionSelect';
import { dialogSelectStyles } from './selectStyles';
import type { AggregateFunc, ChartConfig, ChartRateTimeUnit, ChartType } from './types';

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

const AGGREGATE_OPTIONS = [
  { value: 'count', label: 'Count' },
  { value: 'sum', label: 'Sum' },
  { value: 'avg', label: 'Average' },
  { value: 'min', label: 'Min' },
  { value: 'max', label: 'Max' },
  { value: 'none', label: 'None (raw)' },
];

const Y_TRANSFORM_OPTIONS = [
  { value: 'value', label: 'Value' },
  { value: 'cumulative', label: 'Cumulative' },
  { value: 'rate', label: 'Rate of change' },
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
    filters: config.filters?.some(filter => filter.column)
      ? config.filters
      : config.filterColumn ? [{ column: config.filterColumn }] : config.filters,
    filterColumn: undefined,
  }));
  const [rateStepAmount, setRateStepAmount] = useState(() => String(config.rateXStep?.size ?? 1));
  const [rateTimeUnit, setRateTimeUnit] = useState<ChartRateTimeUnit>(config.rateXStep?.unit ?? 'day');
  const allPaths = getColumnPaths(draft.table);
  const valuePaths = allPaths.filter(path => path.type !== 'reference' && path.type !== 'image' && path.type !== 'bool');

  const isTableType = draft.type === 'table';
  const hasAxes = hasChartAxes(draft.type);
  const isLegacyStacked = (draft.type as string) === 'area-stacked';
  const canStack = draft.type === 'bar' || draft.type === 'area' || isLegacyStacked;
  const canGroup = canStack || draft.type === 'line';
  const yTransform = getChartYTransform(draft);
  const isRate = hasAxes && yTransform === 'rate';
  const rateXAxisKind = hasAxes ? getRateXAxisKind(draft.xColumn, allPaths) : undefined;
  const invalidRate = isRate && !rateXAxisKind;
  const rateUsesTime = rateXAxisKind === 'date';
  const rateStepSize = Number(rateStepAmount);
  const rateUnitOption = RATE_TIME_UNITS.find(option => option.value === rateTimeUnit);
  const validRateStep = rateStepSize > 0 && Number.isFinite(rateStepSize);
  const showYTransformHint = yTransform === 'cumulative' || !rateXAxisKind;
  const needsYCol = draft.aggregate !== 'count' && (draft.aggregate !== 'none' || isRate);
  const showValueFormat = needsYCol && !!draft.yColumn;
  const xColumnLabel = hasAxes ? 'X column' : 'Slice column';
  const yColumnLabel = hasAxes ? 'Y column' : 'Value column';
  const canSave = (isTableType
    ? !!draft.tableRows?.length && draft.tableRows.every(Boolean) && (draft.tableColumns ?? []).every(Boolean)
    : !!draft.xColumn) && (!needsYCol || !!draft.yColumn) && (!isRate || (!invalidRate && validRateStep));

  const set = <K extends keyof ChartConfig>(key: K, val: ChartConfig[K]) =>
    setDraft(d => ({ ...d, [key]: val }));

  const save = () => {
    if (!canSave) return;
    onSave(isRate ? {
      ...draft,
      rateXStep: { size: rateStepSize, unit: rateUsesTime ? rateTimeUnit : undefined },
    } : draft);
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
                <div className="chart-config-field">
                  <div className="app-dialog-label">{xColumnLabel}</div>
                  <ColumnExpressionSelect
                    columns={allPaths}
                    value={draft.xColumn}
                    label={xColumnLabel}
                    onChange={expression => set('xColumn', expression)}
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
                  styles={dialogSelectStyles}
                  isSearchable={false}
                  value={AGGREGATE_OPTIONS.find(o => o.value === draft.aggregate) ?? null}
                  options={AGGREGATE_OPTIONS}
                  onChange={opt => set('aggregate', (opt?.value ?? (isTableType ? 'sum' : 'count')) as AggregateFunc)}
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
            {hasAxes && (
              <div className="chart-config-field">
                <label className="app-dialog-label" htmlFor={id + '-y-transform'}>Y values</label>
                <Select
                  inputId={id + '-y-transform'}
                  aria-errormessage={invalidRate ? id + '-y-transform-hint' : undefined}
                  aria-invalid={invalidRate}
                  styles={{
                    ...dialogSelectStyles,
                    option: (base, state) => ({
                      ...dialogSelectStyles.option(base, state),
                      ...(state.isDisabled && { color: 'var(--color-text-muted)', cursor: 'not-allowed' }),
                    }),
                  }}
                  isSearchable={false}
                  value={Y_TRANSFORM_OPTIONS.find(option => option.value === yTransform)}
                  options={Y_TRANSFORM_OPTIONS}
                  isOptionDisabled={option => option.value === 'rate' && !rateXAxisKind}
                  onChange={option => setDraft(d => ({
                    ...d,
                    yTransform: option?.value === 'value' ? undefined : option?.value,
                    cumulativeY: undefined,
                  }))}
                  menuPortalTarget={document.body}
                  menuPlacement="auto"
                />
                {showYTransformHint && (
                  <div id={id + '-y-transform-hint'}>
                    {yTransform === 'cumulative' && (
                      <p className="chart-config-hint">Add each Y value to its series’ running total in the order shown on the X axis.</p>
                    )}
                    {!rateXAxisKind && (
                      <p className="chart-config-hint">To use Rate of change, choose a numeric X column or set a date column to raw values, Year, or Year-Month.</p>
                    )}
                  </div>
                )}
              </div>
            )}
            {isRate && rateXAxisKind && (
              <div className="chart-config-field">
                <div className="chart-config-pair">
                  <div className="chart-config-field">
                    <label className="app-dialog-label" htmlFor={id + '-rate-amount'}>
                      {rateUsesTime ? 'Rate per' : 'Rate per (X units)'}
                    </label>
                    <input
                      id={id + '-rate-amount'}
                      className="app-dialog-input"
                      type="number"
                      inputMode="decimal"
                      min={0}
                      step="any"
                      value={rateStepAmount}
                      onChange={event => setRateStepAmount(event.target.value)}
                      aria-invalid={!validRateStep}
                      aria-describedby={id + '-rate-step-hint'}
                    />
                  </div>
                  {rateUsesTime && (
                    <div className="chart-config-field">
                      <label className="app-dialog-label" htmlFor={id + '-rate-unit'}>Time unit</label>
                      <Select
                        inputId={id + '-rate-unit'}
                        styles={dialogSelectStyles}
                        isSearchable={false}
                        value={rateUnitOption}
                        options={RATE_TIME_UNITS}
                        onChange={option => setRateTimeUnit(option?.value ?? 'day')}
                        menuPortalTarget={document.body}
                        menuPlacement="auto"
                      />
                    </div>
                  )}
                </div>
                <p className="chart-config-hint" id={id + '-rate-step-hint'}>
                  {validRateStep
                    ? 'Divides each series’ change since its previous observation by the actual X gap, then scales it to this step.'
                    : 'Enter a finite amount greater than zero.'}
                </p>
              </div>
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
                  onChange={expression => set('groupBy', expression || undefined)}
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
                <ColumnExpressionSelect
                  columns={allPaths}
                  value={f.column}
                  label={'Filter column ' + (i + 1)}
                  onChange={expression => setDraft(d => {
                    const filters = [...(d.filters ?? [])];
                    filters[i] = { column: expression };
                    return { ...d, filters };
                  })}
                />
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
          <button type="button" className="btn-primary" onClick={save} disabled={!canSave}>
            {isNew ? 'Add Chart' : 'Save'}
          </button>
        </footer>
      </div>
    </div>
  );
};
