import { useContext, useId } from 'react';
import type { ReportPalette } from '../shared/reportPalettes';
import { ChartPalette } from './reportChartTheme';
import Select from './Select';
import { dialogSelectStyles } from './selectStyles';
import { getReportChartColors, paletteGroups, reportPaletteOptions, reportScaleOptions } from './reportChartColors';
import type { ChartConfig, ReportScale } from './types';

function ScaleSelect({ label, value, onChange }: {
  label: string;
  value: ReportScale;
  onChange: (mode: ReportScale) => void;
}) {
  const id = useId();
  return (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor={id}>{label}</label>
      <Select inputId={id} options={reportScaleOptions}
        value={reportScaleOptions.find(option => option.value === value)}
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
  const chartPalette = useContext(ChartPalette);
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
  const inherited = reportPaletteOptions.find(option => option.value === chartPalette);
  const follow = { value: '' as const, label: `Report default (${inherited?.label})` };
  const selected = reportPaletteOptions.find(option => option.value === config.reportPalette) ?? follow;
  return (
    <div className="chart-config-field">
      <label className="app-dialog-label" htmlFor="report-chart-palette">Chart palette</label>
      <Select<{ value: ReportPalette | ''; label: string }>
        inputId="report-chart-palette"
        options={[follow, ...paletteGroups]}
        value={selected}
        isSearchable={false}
        styles={dialogSelectStyles}
        onChange={option => onChange({ ...config, reportPalette: option?.value || undefined })}
        formatOptionLabel={option => (
          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
            <span>{option.label}</span>
            <span aria-hidden="true" style={{ display: 'inline-flex', gap: 2 }}>
              {getReportChartColors(option.value || chartPalette).slice(0, 5).map((color, index) => (
                <span key={index} style={{ width: 11, height: 11, borderRadius: 2, backgroundColor: color }} />
              ))}
            </span>
          </span>
        )}
      />
    </div>
  );
}
