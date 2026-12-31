import { useId } from 'react';
import { dimSortKey } from './chartData';
import { ChartFilterControl } from './ChartFilterControl';
import { getChartFilters, getChartFilterValues, getChartRangeKind } from './chartFilters';
import { ColumnExpressionSelect } from './ColumnExpressionSelect';
import type { ColumnPath } from './columnExpressions';
import Select from './Select';
import { dialogSelectStyles } from './selectStyles';
import type { ChartConfig, ChartFilterConfig, ChartFilterType } from './types';
import type { UseAppStateReturn } from './useAppState';
import { useSheetRows } from './useSheetRows';

const FILTER_TYPE_OPTIONS: { value: ChartFilterType; label: string }[] = [
  { value: 'multi', label: 'Multi-select' },
  { value: 'single', label: 'Single select' },
  { value: 'range', label: 'Range' },
];

type ChartFilterFieldsProps = {
  draft: Pick<ChartConfig, 'table' | 'filters' | 'reportFilters'>;
  onChange: (changes: Pick<ChartConfig, 'filters' | 'reportFilters'>) => void;
  reportState?: UseAppStateReturn;
  tableIds: string[];
  getColumnPaths: (tableId: string) => ColumnPath[];
};

export function ChartFilterFields({ draft, onChange, reportState, tableIds, getColumnPaths }: ChartFilterFieldsProps) {
  const id = useId();
  const allPaths = getColumnPaths(draft.table);
  const reportFilters = reportState ? getChartFilters(draft, allPaths) : [];
  const filterRows = useSheetRows(reportState, reportFilters.length && tableIds.includes(draft.table) ? [draft.table] : []);
  const filterStatus = reportState && reportFilters.length > 0 && (
    filterRows.error ? <p role="alert">{filterRows.error} <button type="button" className="btn-secondary btn-sm" onClick={filterRows.retry}>Retry</button></p>
      : !reportState.bookReady || filterRows.loading ? <p role="status">Loading filter values…</p>
      : !tableIds.includes(draft.table) ? <p role="status">Table data is unavailable.</p>
      : null
  );

  const updateFilters = (filters: ChartFilterConfig[]) => {
    if (!reportState || !draft.reportFilters) {
      onChange({ filters });
      return;
    }
    const keys = new Set(getChartFilters({ table: draft.table, filters }, allPaths).map(filter => filter.key));
    const reportFilters = Object.fromEntries(Object.entries(draft.reportFilters).filter(([key]) => keys.has(key)));
    onChange({ filters, reportFilters });
  };

  const changeFilter = (index: number, changes: Partial<ChartFilterConfig>) => {
    updateFilters((draft.filters ?? []).map((filter, i) => {
      if (i !== index) return filter;
      const next = { ...filter, ...changes };
      if (next.type === 'range' && !getChartRangeKind(next.column, allPaths)) next.type = 'multi';
      return next;
    }));
  };

  return (
    <section className="chart-config-section" aria-labelledby={id + '-filters'}>
      <div className="chart-config-filters-header">
        <h3 id={id + '-filters'}>{reportState ? 'Fixed filters' : 'Filters'} <span className="chart-config-optional">(optional)</span></h3>
        <button
          type="button"
          className="btn-secondary btn-sm"
          onClick={() => onChange({ filters: [...(draft.filters ?? []), { column: '' }] })}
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
              onClick={() => updateFilters((draft.filters ?? []).filter((_, j) => j !== i))}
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
                  onChange={value => onChange({ reportFilters: { ...draft.reportFilters, [filter.key]: value } })}
                />
              </div>
            )}
          </div>
        );
      })}
    </section>
  );
}
