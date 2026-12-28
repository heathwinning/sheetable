import * as chromatic from 'd3-scale-chromatic';
import { defaultReportPalette, reportPalettes, type ReportPalette } from '../shared/reportPalettes';
import type { ReportScale } from './types';

export const reportScaleOptions: { value: ReportScale; label: string }[] = [
  { value: 'off', label: 'Off' },
  { value: 'range', label: 'Table min to max' },
  { value: 'zero', label: 'Zero-centred' },
];

export const paletteGroups = Object.entries(reportPalettes).map(([label, schemes]) => ({
  label,
  options: Object.entries(schemes).map(([key, name]) => ({
    value: key as ReportPalette,
    label: ['Tableau10', 'Category10', 'Observable10'].includes(key) ? name : `ColorBrewer ${name}`,
  })),
}));
export const reportPaletteOptions = paletteGroups.flatMap(group => group.options);

export function getReportChartColors(palette: ReportPalette = defaultReportPalette, count = 5): readonly string[] {
  const scheme = chromatic[`scheme${palette}`];
  // Categorical palettes have fixed colours. Sequential and diverging palettes
  // supply discrete variants from three classes up to the provider's maximum.
  if (typeof scheme[0] === 'string') return scheme as readonly string[];
  const sets = scheme as ReadonlyArray<readonly string[]>;
  const colors = sets[Math.max(3, Math.min(count, sets.length - 1))];
  return count < 3 ? colors.slice(-Math.max(1, count)) : colors;
}

/** A white midpoint with intensity relative to the largest absolute change. */
export function getChangeCellStyle(value: unknown, maximum: number): { backgroundColor: string; color: string } | undefined {
  if (typeof value !== 'number' || !Number.isFinite(value)) return undefined;
  const intensity = maximum > 0 && Number.isFinite(maximum) ? Math.min(1, Math.abs(value) / maximum) : 0;
  const target = value < 0 ? [239, 126, 126] : [107, 190, 134];
  const rgb = target.map(channel => Math.round(255 + (channel - 255) * intensity));
  return { backgroundColor: `rgb(${rgb.join(', ')})`, color: '#17211b' };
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
  if (mode === 'zero') {
    const maximum = Math.max(Math.abs(min), Math.abs(max));
    return (value: unknown) => getChangeCellStyle(value, maximum);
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
    return getChangeCellStyle(position, 1);
  };
}
