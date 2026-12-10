import { applyValueFormat } from './chartFormat';
import { parseTemporalUnknown } from './dateFormat';
import type { ColumnType } from './types';

type FormatOption = { value: string; label: string };
type FormatKind = 'number' | 'date' | 'datetime' | 'text' | 'bool';

const formatKinds: Partial<Record<ColumnType, FormatKind>> = {
  integer: 'number',
  decimal: 'number',
  calculated: 'number',
  date: 'date',
  datetime: 'datetime',
  text: 'text',
  bool: 'bool',
};

const numberPresets = [
  { value: '{value:,.16~r}', label: 'Thousands separator' },
  { value: '{value:,.2f}', label: 'Two decimal places' },
  { value: '{value:,.2~%}', label: 'Percentage' },
  { value: '{value:$,.2f}', label: 'Currency' },
];

function datePresets(withTime: boolean): FormatOption[] {
  return [
    { pattern: '%Y-%m-%d', label: 'Year first' },
    { pattern: '%d/%m/%Y', label: 'Day first' },
    { pattern: '%m/%d/%Y', label: 'Month first' },
  ].map(({ pattern, label }) => ({
    value: `{date:${pattern}${withTime ? ' %H:%M:%S' : ''}}`,
    label,
  }));
}

const presets: Record<FormatKind, FormatOption[]> = {
  number: numberPresets,
  date: datePresets(false),
  datetime: datePresets(true),
  text: [
    { value: '{upper}', label: 'Uppercase' },
    { value: '{lower}', label: 'Lowercase' },
  ],
  bool: [{ value: '{yesNo}', label: 'Yes / No' }],
};

const legacyDatePatterns: Record<string, string> = {
  iso: '%Y-%m-%d',
  'day-first': '%d/%m/%Y',
  'month-first': '%m/%d/%Y',
  'month-name': '%-d %b %Y',
};

const legacyTemplates: Partial<Record<FormatKind, ReadonlyMap<string, string>>> = {
  number: new Map([
    ['grouped', numberPresets[0].value],
    ['decimal-2', numberPresets[1].value],
    ['percent', numberPresets[2].value],
    ...['AUD', 'USD', 'EUR', 'GBP'].map(currency =>
      [currency.toLowerCase(), `{value:,.2f} ${currency}`] as const),
  ]),
  date: new Map(Object.entries(legacyDatePatterns).map(([key, pattern]) => [key, `{date:${pattern}}`])),
  datetime: new Map(Object.entries(legacyDatePatterns).map(([key, pattern]) => [key, `{date:${pattern} %H:%M:%S}`])),
  bool: new Map([['yes-no', '{yesNo}']]),
  text: new Map([['uppercase', '{upper}'], ['lowercase', '{lower}']]),
};

const booleanLabels = new Map([
  ['true', 'Yes'], ['1', 'Yes'], ['yes', 'Yes'],
  ['false', 'No'], ['0', 'No'], ['no', 'No'],
]);

export function getColumnFormatPresets(type: ColumnType): readonly FormatOption[] {
  const kind = formatKinds[type];
  return kind ? presets[kind] : [];
}

export function getColumnFormatTemplate(type: ColumnType, value?: string): string {
  const kind = formatKinds[type];
  if (!kind || !value) return '';
  return legacyTemplates[kind]?.get(value) ?? value;
}

export function canKeepColumnFormat(oldType: ColumnType, newType: ColumnType): boolean {
  return formatKinds[oldType] === formatKinds[newType];
}

export function getColumnDisplayFormat(type: ColumnType, savedFormat?: string): ((raw: string) => string) | undefined {
  const kind = formatKinds[type];
  const template = getColumnFormatTemplate(type, savedFormat);
  if (!kind || !template) return undefined;

  return raw => {
    if (!raw.trim()) return raw;
    switch (kind) {
      case 'number':
        return Number.isFinite(Number(raw)) ? applyValueFormat(template, { value: raw }) : raw;
      case 'date':
      case 'datetime': {
        const date = parseTemporalUnknown(raw);
        return date ? applyValueFormat(template, { date, value: raw }) : raw;
      }
      case 'text':
        return applyValueFormat(template, { value: raw, upper: raw.toLocaleUpperCase(), lower: raw.toLocaleLowerCase() });
      case 'bool': {
        const yesNo = booleanLabels.get(raw.trim().toLowerCase());
        return yesNo ? applyValueFormat(template, { value: raw, yesNo }) : raw;
      }
    }
  };
}

export function previewColumnDisplayFormat(type: ColumnType, template: string): string {
  const kind = formatKinds[type];
  const format = getColumnDisplayFormat(type, template);
  if (!kind || !format) return '';
  const samples: Record<FormatKind, string> = {
    number: /\{value:[^}]*[%p]\}/.test(template) ? '0.125' : '1234.567',
    date: '2026/04/03',
    datetime: '2026/04/03 14:30:00',
    text: 'Sheetable',
    bool: 'true',
  };
  return format(samples[kind]);
}
