import { useContext, useId } from 'react';
import { ChartTheme } from './reportChartTheme';
import Select from './Select';
import { dialogSelectStyles } from './selectStyles';
import { getReportChartColors, type ReportPalette } from './reportChartColors';
import type { ChartConfig, ReportScale } from './types';

const options: { value: ReportPalette; label: string }[] = [
  { value: 'theme', label: 'Follow report theme' },
  { value: 'editorial', label: 'Editorial' },
  { value: 'studio', label: 'Studio' },
  { value: 'journal', label: 'Journal' },
  { value: 'classic', label: 'Classic chart colours' },
];

const scaleOptions: { value: ReportScale; label: string }[] = [
  { value: 'off', label: 'Off' },
  { value: 'range', label: 'Table min to max' },
  { value: 'zero', label: 'Zero-centred' },
];

export function ScaleSelect({ label, value, onChange }: {
  label: string;
  value: ReportScale;
  onChange: (mode: ReportScale) => void;
}) {
  const id = useId();
  return (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor={id}>{label}</label>
      <Select inputId={id} options={scaleOptions}
        value={scaleOptions.find(option => option.value === value)}
        isSearchable={false} styles={dialogSelectStyles}
        onChange={option => onChange(option?.value ?? 'off')} />
      {value !== 'off' && <span aria-hidden="true" style={{ width: 64, height: 12, borderRadius: 3,
        background: 'linear-gradient(to right, #ef7e7e, white, #6bbe86)' }} />}
    </div>
  );
}

export function ReportChartAppearance({ config, onChange }: {
  config: ChartConfig;
  onChange: (config: ChartConfig) => void;
}) {
  const { theme, accent } = useContext(ChartTheme);
  if (config.type === 'table') {
    const valueScale = config.reportValueScale ?? 'off';
    const percentScale = config.reportPercentScale ?? (config.reportChangeScale ? 'zero' : 'off');
    const totals = config.reportScaleTotals ?? !!config.reportChangeScale;
    return (
      <div className="chart-config-field">
        <span className="app-dialog-label">Conditional formatting</span>
        <ScaleSelect label="Values" value={valueScale}
          onChange={reportValueScale => onChange({ ...config, reportValueScale })} />
        {config.tablePercentChange && !!config.tableColumns?.[0] && <ScaleSelect label="% change" value={percentScale}
          onChange={reportPercentScale => onChange({ ...config, reportPercentScale })} />}
        <p className="chart-config-hint">Table min to max colours the lowest value red and the highest green. Zero-centred uses a symmetric scale with zero in white.</p>
        {(valueScale !== 'off' || (config.tablePercentChange && !!config.tableColumns?.[0] && percentScale !== 'off')) &&
          <label className="chart-config-checkbox">
            <input type="checkbox" checked={totals}
              onChange={event => onChange({ ...config, reportScaleTotals: event.target.checked })} />
            Include totals and subtotals
          </label>}
      </div>
    );
  }
  const selected = options.find(option => option.value === (config.reportPalette ?? 'theme')) ?? options[0];
  return (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor="report-chart-palette">Chart palette</label>
      <Select
        inputId="report-chart-palette"
        options={options}
        value={selected}
        isSearchable={false}
        styles={dialogSelectStyles}
        onChange={option => onChange({ ...config, reportPalette: option?.value ?? 'theme' })}
        formatOptionLabel={option => (
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
            <span>{option.label}</span>
            <span aria-hidden="true" style={{ display: 'inline-flex', gap: 2 }}>
              {getReportChartColors(option.value, theme, accent).slice(0, 4).map((color, index) => (
                <span key={index} style={{ width: 11, height: 11, borderRadius: 2, backgroundColor: color }} />
              ))}
            </span>
          </span>
        )}
      />
    </div>
  );
}
