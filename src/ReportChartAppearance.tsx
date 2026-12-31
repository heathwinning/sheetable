import { useContext } from 'react';
import type { ReportPalette } from '../shared/reportPalettes';
import { ChartDirection, ChartPalette } from './reportChartTheme';
import Select from './Select';
import { dialogSelectStyles } from './selectStyles';
import { getReportChartColors, getReportPaletteStep, paletteGroups, reportPaletteOptions } from './reportChartColors';
import type { ChartConfig } from './types';

export function ReportChartAppearance({ config, onChange }: {
  config: ChartConfig;
  onChange: (config: ChartConfig) => void;
}) {
  const chartPalette = useContext(ChartPalette);
  const chartDirection = useContext(ChartDirection);
  if (config.type === 'table') return null;
  const inherited = reportPaletteOptions.find(option => option.value === chartPalette);
  const follow = { value: '' as const, label: `Report default (${inherited?.label})` };
  const selected = reportPaletteOptions.find(option => option.value === config.reportPalette) ?? follow;
  const direction = config.reportDirection ?? chartDirection;
  const directionOptions = [
    { value: '' as const, label: `Report default (${chartDirection === 'reverse' ? 'Reversed' : 'Standard'})` },
    { value: 'normal' as const, label: 'Standard' },
    { value: 'reverse' as const, label: 'Reversed' },
  ];
  const paletteStep = getReportPaletteStep(config);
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
              {getReportChartColors(option.value || chartPalette, 5, direction === 'reverse', paletteStep).slice(0, 5).map((color, index) => (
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
      <label className="chart-config-field" htmlFor="report-chart-palette-step">
        <span className="app-dialog-label">Categorical palette step</span>
        <input id="report-chart-palette-step" className="app-dialog-input" type="number" min={1} max={11} step={1}
          value={paletteStep} onChange={event => {
            const step = Number(event.target.value);
            if (Number.isSafeInteger(step) && step >= 1 && step <= 11) {
              onChange({ ...config, reportPaletteStep: step, reportPaletteSpacing: undefined });
            }
          }} />
      </label>
      <p className="chart-config-hint">1 uses consecutive swatches; larger steps skip colors. The step is limited to avoid repeating colors.</p>
    </div>
  );
}
