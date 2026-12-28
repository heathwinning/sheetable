import { reportThemes } from './reportTemplates';
import type { ChartConfig, ReportScale } from './types';

export const CLASSIC_CHART_COLORS = ['#6366f1', '#22d3ee', '#f59e0b', '#10b981', '#ef4444', '#8b5cf6', '#f97316', '#06b6d4'];

const palettes = {
  editorial: ['#245b50', '#b47437', '#537b9b', '#a45359', '#73874b', '#87629a', '#387e80', '#b47b63'],
  studio: ['#514686', '#c06183', '#487b9e', '#9a6735', '#587a56', '#8462a4', '#b45645', '#517f83'],
  journal: ['#983f2a', '#507b72', '#b48335', '#526d95', '#855980', '#6c7948', '#a95c65', '#497a84'],
};

export type ReportPalette = NonNullable<ChartConfig['reportPalette']>;

export function getReportChartColors(palette: ReportPalette = 'theme', theme = 'editorial', accent = ''): string[] {
  if (palette === 'classic') return CLASSIC_CHART_COLORS;
  if (palette !== 'theme') return palettes[palette];
  const base = Object.hasOwn(palettes, theme) ? palettes[theme as keyof typeof palettes] : palettes.editorial;
  const validAccent = /^#[0-9a-f]{6}$/i.test(accent) ? accent : undefined;
  return [validAccent ?? reportThemes.find(option => option.value === theme)?.accent ?? base[0], ...base.slice(1)];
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
