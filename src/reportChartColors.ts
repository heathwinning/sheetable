import { extent } from 'd3-array';
import { scaleDiverging } from 'd3-scale';
import type { ReportColumnFormat, ReportTableView } from '../shared/reportTypes';
import type { ReportColumn } from './reportTableView';
import * as carto from 'cartocolor';
import { interpolateRgb, piecewise } from 'd3-interpolate';
import tinycolor from 'tinycolor2';
import { defaultReportPalette, isReportPalette, reportPalettes, type ReportPalette } from '../shared/reportPalettes';
import type { ChartConfig, ReportScale } from './types';

export const paletteGroups = Object.entries(reportPalettes).map(([label, schemes]) => ({
  label,
  options: Object.entries(schemes).map(([key, name]) => ({ value: key as ReportPalette, label: name })),
}));

// Puck's select field has a flat options list.
export const reportPaletteOptions = paletteGroups.flatMap(group => group.options.map(option =>
  ({ ...option, label: `${group.label} · ${option.label}` })));

type PaletteSampler = (count: number, step: number) => string[];

// Studio is the darkest report paper. Keep the relative brightness of ramp
// stops by applying the same amount of shading to the whole ramp.
const contrast = (color: string) => tinycolor.readability('#f3f1fa', color);
function onPaper(colors: string[]) {
  const lightest = colors.reduce((a, b) => contrast(a) < contrast(b) ? a : b);
  if (contrast(lightest) >= 3) return colors;
  let low = 0;
  let high = 100;
  while (high - low > 0.1) {
    const mid = (low + high) / 2;
    if (contrast(tinycolor.mix(lightest, '#000', mid).toHexString()) >= 3.03) high = mid;
    else low = mid;
  }
  return colors.map(color => tinycolor.mix(color, '#000', high).toHexString());
}

function preparePalette(palette: ReportPalette): PaletteSampler {
  const scheme = carto[palette];
  if (scheme.tags.includes('qualitative')) {
    const maxSize = Math.max(...Object.keys(scheme).filter(key => /^\d+$/.test(key)).map(Number));
    const swatches = scheme[maxSize];
    const colors = (palette.startsWith('cb_') ? swatches : swatches.slice(0, -1))
      .map(color => onPaper([color])[0]);
    return (count: number, step: number) => {
      const length = Math.min(count, colors.length);
      const maxStep = length > 1 ? Math.floor((colors.length - 1) / (length - 1)) : 1;
      const interval = Math.min(Number.isSafeInteger(step) ? Math.max(1, step) : 1, Math.max(1, maxStep));
      return Array.from({ length }, (_, i) => colors[i * interval]);
    };
  }
  const stops = onPaper([...scheme[7]]);
  if (!scheme.tags.includes('diverging') && contrast(stops[0]) < contrast(stops[6])) {
    // Start sequential scales at the dark end without mutating CARTO's data.
    stops.reverse();
  }
  const sample = piecewise(interpolateRgb, stops);
  return (count: number) => Array.from({ length: count }, (_, i) =>
    tinycolor(sample(count === 1 ? 0 : i / (count - 1))).toHexString());
}

const palettes = new Map<ReportPalette, PaletteSampler>(reportPaletteOptions.map(({ value }) =>
  [value, preparePalette(value)]));

export function getReportChartColors(
  palette: ReportPalette = defaultReportPalette,
  count = 5,
  reversed = false,
  step = 1,
): readonly string[] {
  const sample = palettes.get(isReportPalette(palette) ? palette : defaultReportPalette)!;
  const colors = sample(Math.max(1, count), step);
  return reversed ? colors.reverse() : colors;
}

export function getReportPaletteStep(config: Pick<ChartConfig, 'reportPaletteStep' | 'reportPaletteSpacing'>): number {
  if (typeof config.reportPaletteStep === 'number' && Number.isSafeInteger(config.reportPaletteStep)
    && config.reportPaletteStep >= 1 && config.reportPaletteStep <= 11) {
    return config.reportPaletteStep;
  }
  if (config.reportPaletteSpacing === 'spaced') return 11;
  if (typeof config.reportPaletteSpacing === 'number') {
    return 1 + Math.round(Math.max(0, Math.min(100, config.reportPaletteSpacing)) / 10);
  }
  return 1;
}

// Use ColorBrewer endpoints with an independently configurable midpoint.
function endpoints(label: string, colors: string[]) {
  return { label, low: colors[0], high: colors[colors.length - 1] };
}

export const tableSchemes = [
  endpoints('Red to green', carto.cb_RdYlGn[7]),
  endpoints('Red to blue', carto.cb_RdBu[7]),
  endpoints('Purple to green', carto.cb_PRGn[7]),
  endpoints('Orange to purple', carto.cb_PuOr[7]),
];

export function columnFormat(view: ReportTableView | undefined, key: string, legacy?: ReportScale,
  includeTotal = false): ReportColumnFormat | undefined {
  if (view?.formats && Object.hasOwn(view.formats, key)) return view.formats[key];
  // Existing reports inherit their enabled columns and direction until overridden.
  if (!legacy || legacy === 'off') return;
  const { low, high } = tableSchemes[0];
  return legacy.endsWith('-reversed')
    ? { type: 'scale', low: high, high: low, includeTotal }
    : { type: 'scale', low, high, includeTotal };
}

function cellStyle(backgroundColor: string) {
  return { backgroundColor, color: tinycolor.mostReadable(backgroundColor, ['#000', '#fff']).toHexString() };
}

export function columnStyle<T>(rows: T[], column: ReportColumn<T>, totalRow?: T) {
  const { format, number } = column;
  if (!format || format.type === 'off') return () => undefined;
  if (format.type === 'fill') {
    const style = cellStyle(format.color);
    return (row: T) => row === totalRow && !format.includeTotal ? undefined : style;
  }
  if (!number) return () => undefined;
  const { midpoint = 0, midColor = '#ffffff', lowerLimit, upperLimit } = format;
  let low = lowerLimit, high = upperLimit;
  if (low === undefined || high === undefined) {
    const values = totalRow !== undefined && format.includeTotal ? [...rows, totalRow] : rows;
    const [min, max] = extent(values, row => {
      const value = number(row);
      return Number.isFinite(value) ? value : undefined;
    });
    // Keep automatic gradients symmetric. A capped side must not stretch the other side.
    const distance = Math.max(0, low === undefined ? midpoint - (min ?? midpoint) : 0,
      high === undefined ? (max ?? midpoint) - midpoint : 0);
    low ??= midpoint - distance;
    high ??= midpoint + distance;
  }
  const scale = scaleDiverging([low, midpoint, high], [format.low, midColor, format.high]).clamp(true);
  return (row: T) => {
    if (row === totalRow && !format.includeTotal) return;
    const value = number(row);
    if (value != null && Number.isFinite(value)) return cellStyle(scale(value));
  };
}
