import * as carto from 'cartocolor';
import { interpolateRgb, piecewise } from 'd3-interpolate';
import tinycolor from 'tinycolor2';
import { defaultReportPalette, isReportPalette, reportPalettes, type ReportPalette } from '../shared/reportPalettes';
import type { ReportScale } from './types';

export const reportScaleOptions: { value: ReportScale; label: string }[] = [
  { value: 'off', label: 'Off' },
  { value: 'range', label: 'Table min to max' },
  { value: 'range-reversed', label: 'Table min to max (reversed)' },
  { value: 'zero', label: 'Zero-centred' },
  { value: 'zero-reversed', label: 'Zero-centred (reversed)' },
];

export const paletteGroups = Object.entries(reportPalettes).map(([label, schemes]) => ({
  label,
  options: Object.entries(schemes).map(([key, name]) => ({ value: key as ReportPalette, label: name })),
}));

// Puck's select field has a flat options list.
export const reportPaletteOptions = paletteGroups.flatMap(group => group.options.map(option =>
  ({ ...option, label: `${group.label} · ${option.label}` })));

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

function preparePalette(palette: ReportPalette) {
  const scheme = carto[palette];
  if (scheme.tags.includes('qualitative')) {
    // CARTO appends grey for unclassified values. Categories can be
    // adjusted independently since their brightness doesn't encode order.
    const colors = scheme[11].slice(0, -1).map(color => onPaper([color])[0]);
    return (count: number) => colors.slice(0, count);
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

const palettes = new Map(reportPaletteOptions.map(({ value }) => [value, preparePalette(value)]));

export function getReportChartColors(palette: ReportPalette = defaultReportPalette, count = 5, reversed = false): readonly string[] {
  const sample = palettes.get(isReportPalette(palette) ? palette : defaultReportPalette)!;
  const colors = sample(Math.max(1, count));
  return reversed ? colors.reverse() : colors;
}

export const tableStops = [...carto.Temps[7]].reverse();
const tableColor = piecewise(interpolateRgb, tableStops);

export function getChangeCellStyle(value: unknown, maximum: number): { backgroundColor: string; color: string } | undefined {
  if (typeof value !== 'number' || !Number.isFinite(value)) return undefined;
  const position = maximum > 0 && Number.isFinite(maximum) ? Math.max(-1, Math.min(1, value / maximum)) : 0;
  const backgroundColor = tableColor((position + 1) / 2);
  const color = tinycolor.mostReadable(backgroundColor, ['#000', '#fff']).toHexString();
  return { backgroundColor, color };
}

const noColour = (): undefined => undefined;

/** Build one scale from the finite numeric cells in the selected fields. */
export function getTableScale(rows: Record<string, unknown>[], fields: string[], mode: ReportScale) {
  if (mode === 'off') return noColour;
  let min = Infinity;
  let max = -Infinity;
  for (const row of rows) {
    for (const field of fields) {
      const value = row[field];
      if (typeof value !== 'number' || !Number.isFinite(value)) continue;
      min = Math.min(min, value);
      max = Math.max(max, value);
    }
  }
  if (min === Infinity) return noColour;
  const direction = mode.endsWith('-reversed') ? -1 : 1;
  if (mode === 'zero' || mode === 'zero-reversed') {
    const maximum = Math.max(Math.abs(min), Math.abs(max));
    return (value: unknown) => getChangeCellStyle(typeof value === 'number' ? direction * value : value, maximum);
  }
  return (value: unknown) => {
    if (typeof value !== 'number' || !Number.isFinite(value)) return undefined;
    if (min === max) return getChangeCellStyle(0, 1);
    // A range crossing zero has its neutral point at zero. Otherwise use the midpoint.
    let position: number;
    if (min < 0 && max > 0) {
      position = value < 0 ? value / -min : value / max;
    } else {
      position = 2 * ((value - min) / (max - min)) - 1;
    }
    return getChangeCellStyle(direction * position, 1);
  };
}
