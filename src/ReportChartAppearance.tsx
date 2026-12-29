import { useContext, useId } from 'react';
import type { ReportPalette } from '../shared/reportPalettes';
import { ChartDirection, ChartPalette } from './reportChartTheme';
import Select from './Select';
import { dialogSelectStyles } from './selectStyles';
import { getReportChartColors, paletteGroups, reportPaletteOptions, reportScaleOptions, tableStops } from './reportChartColors';
import type { ChartConfig, ReportScale } from './types';

function ScaleSelect({ label, value, onChange }: {
  label: string;
  value: ReportScale;
  onChange: (mode: ReportScale) => void;
}) {
  const id = useId();
  const reversed = value === 'range-reversed' || value === 'zero-reversed';
  const zeroCentred = value === 'zero' || value === 'zero-reversed';
  return (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor={id}>{label}</label>
      <Select inputId={id} options={reportScaleOptions}
        value={reportScaleOptions.find(option => option.value === value)}
        isSearchable={false} styles={dialogSelectStyles}
        onChange={option => onChange(option?.value ?? 'off')} />
      {value !== 'off' && <>
        <span aria-hidden="true" style={{ width: 64, height: 12, borderRadius: 3,
          background: `linear-gradient(to right, ${(reversed ? [...tableStops].reverse() : tableStops).join(', ')})` }} />
        <span className="chart-config-hint">{zeroCentred ? 'Zero-centred' : 'Table min to max'} · {reversed ? 'Low teal, high red' : 'Low red, high teal'}</span>
      </>}
    </div>
  );
}

export function ReportChartAppearance({ config, onChange }: {
  config: ChartConfig;
  onChange: (config: ChartConfig) => void;
}) {
  const chartPalette = useContext(ChartPalette);
  const chartDirection = useContext(ChartDirection);
  if (config.type === 'table') {
    const valueScale = config.reportValueScale ?? 'off';
    const percentScale = config.reportPercentScale ?? 'off';
    const totals = config.reportScaleTotals ?? false;
    return (
      <div className="chart-config-field">
        <span className="app-dialog-label">Conditional formatting</span>
        <ScaleSelect label="Values" value={valueScale}
          onChange={reportValueScale => onChange({ ...config, reportValueScale })} />
        {config.tablePercentChange && !!config.tableColumns?.[0] && <ScaleSelect label="% change" value={percentScale}
          onChange={reportPercentScale => onChange({ ...config, reportPercentScale })} />}
        <p className="chart-config-hint">Table min to max uses the table’s value range. Zero-centred uses a symmetric scale with zero at the midpoint.</p>
        {config.tableTotalPosition !== 'none' && (valueScale !== 'off' || (config.tablePercentChange && !!config.tableColumns?.[0] && percentScale !== 'off')) &&
          <label className="chart-config-checkbox">
            <input type="checkbox" checked={totals}
              onChange={event => onChange({ ...config, reportScaleTotals: event.target.checked })} />
            Include totals and subtotals
          </label>}
      </div>
    );
  }
  const inherited = reportPaletteOptions.find(option => option.value === chartPalette);
  const follow = { value: '' as const, label: `Report default (${inherited?.label})` };
  const selected = reportPaletteOptions.find(option => option.value === config.reportPalette) ?? follow;
  const direction = config.reportDirection ?? chartDirection;
  const directionOptions = [
    { value: '' as const, label: `Report default (${chartDirection === 'reverse' ? 'Reversed' : 'Standard'})` },
    { value: 'normal' as const, label: 'Standard' },
    { value: 'reverse' as const, label: 'Reversed' },
  ];
  return (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor="report-chart-palette">Chart palette</label>
      <Select<{ value: ReportPalette | ''; label: string }>
        inputId="report-chart-palette"
        options={[{ label: 'Report', options: [follow] }, ...paletteGroups]}
        value={selected}
        isSearchable={false}
        styles={dialogSelectStyles}
        onChange={option => onChange({ ...config, reportPalette: option?.value || undefined })}
        formatOptionLabel={option => (
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
            <span>{option.label}</span>
            <span aria-hidden="true" style={{ display: 'inline-flex', gap: 2 }}>
              {getReportChartColors(option.value || chartPalette, 5, direction === 'reverse').slice(0, 5).map((color, index) => (
                <span key={index} style={{ width: 11, height: 11, borderRadius: 2, backgroundColor: color }} />
              ))}
            </span>
          </span>
        )}
      />
      <p className="chart-config-hint">
        <a href="https://carto.com/carto-colors/" target="_blank" rel="noreferrer">CARTOColors</a> by CARTO
        {' · '}<a href="https://creativecommons.org/licenses/by/4.0/" target="_blank" rel="noreferrer">CC BY 4.0</a>
        {' · '}Colours adjusted for light backgrounds.
      </p>
      <label className="app-dialog-label" htmlFor="report-chart-direction">Colour order</label>
      <Select
        inputId="report-chart-direction"
        options={directionOptions}
        value={directionOptions.find(option => option.value === (config.reportDirection ?? ''))}
        isSearchable={false}
        styles={dialogSelectStyles}
        onChange={option => onChange({ ...config, reportDirection: option?.value || undefined })}
      />
    </div>
  );
}
