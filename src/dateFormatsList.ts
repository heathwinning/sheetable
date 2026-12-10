import { timeFormat, timeParse } from 'd3-time-format';

// Keep the historical parser IDs for import detection and the formats they
// already accept. Edited patterns use the same D3 date syntax as display formats.
export const DATE_FORMATS = [
  { value: 'yyyy/mm/dd', pattern: '%Y/%m/%d', parse: (s: string) => matchDate(s, /^(\d{4})\/(\d{1,2})\/(\d{1,2})$/, [1, 2, 3]) },
  { value: 'yyyy-mm-dd', pattern: '%Y-%m-%d', parse: (s: string) => matchDate(s, /^(\d{4})-(\d{1,2})-(\d{1,2})$/, [1, 2, 3]) },
  { value: 'dd/mm/yyyy', pattern: '%d/%m/%Y', parse: (s: string) => matchDate(s, /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/, [3, 2, 1]) },
  { value: 'mm/dd/yyyy', pattern: '%m/%d/%Y', parse: (s: string) => matchDate(s, /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/, [3, 1, 2]) },
  { value: 'dd-mm-yyyy', pattern: '%d-%m-%Y', parse: (s: string) => matchDate(s, /^(\d{1,2})-(\d{1,2})-(\d{4})$/, [3, 2, 1]) },
  { value: 'dd.mm.yyyy', pattern: '%d.%m.%Y', parse: (s: string) => matchDate(s, /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/, [3, 2, 1]) },
  { value: 'd-mmm-yyyy', pattern: '%-d-%b-%Y', parse: parseDayMonthName },
  { value: 'mmm-d-yyyy', pattern: '%b %-d, %Y', parse: parseMonthNameDay },
];

function matchDate(value: string, re: RegExp, order: number[]): string | null {
  const m = value.trim().match(re);
  if (!m) return null;
  const [y, mo, d] = order.map(i => Number(m[i]));
  return validDate(y, mo, d) ? `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}` : null;
}

function validDate(y: number, mo: number, d: number): boolean {
  const dt = new Date(y, mo - 1, d);
  return dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d;
}

function formatDate(d: Date): string {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

const monthNumbers: Record<string, string> = { jan:'01',feb:'02',mar:'03',apr:'04',may:'05',jun:'06',jul:'07',aug:'08',sep:'09',oct:'10',nov:'11',dec:'12' };
function parseDayMonthName(s: string): string | null {
  const m = s.match(/^(\d{1,2})[- ](\w{3})[- ](\d{4})$/);
  if (!m || !monthNumbers[m[2].toLowerCase()]) return null;
  return `${m[3]}-${monthNumbers[m[2].toLowerCase()]}-${m[1].padStart(2, '0')}`;
}
function parseMonthNameDay(s: string): string | null {
  const m = s.match(/^(\w{3})[- ](\d{1,2}),?\s*(\d{4})$/);
  if (!m || !monthNumbers[m[1].toLowerCase()]) return null;
  return `${m[3]}-${monthNumbers[m[1].toLowerCase()]}-${m[2].padStart(2, '0')}`;
}

function parseAutoDate(value: string): string | null {
  const iso = DATE_FORMATS.find(f => f.value === 'yyyy-mm-dd')!.parse(value);
  if (iso) return iso;
  const d = new Date(value);
  return Number.isNaN(d.getTime()) ? null : formatDate(d);
}

export function parseDateFormat(value: string, format: string): string | null {
  if (format === 'auto') return parseAutoDate(value);
  const preset = DATE_FORMATS.find(f => f.value === format || f.pattern === format);
  return preset ? preset.parse(value.trim()) : parseD3Pattern(value, format);
}

function parseD3Pattern(value: string, pattern: string): string | null {
  if (!/%[-_0]?[a-z]/i.test(pattern)) return null;
  const input = value.trim();
  const parsed = timeParse(pattern)(input);
  if (!parsed || Number.isNaN(parsed.getTime()) || timeFormat(pattern)(parsed) !== input) return null;
  const date = formatDate(parsed);
  const includesTime = /%[-_0]?[HIMSpxXcQsr]/.test(pattern);
  return includesTime
    ? `${date}T${String(parsed.getHours()).padStart(2, '0')}:${String(parsed.getMinutes()).padStart(2, '0')}:${String(parsed.getSeconds()).padStart(2, '0')}`
    : date;
}

const dateFormatPresets = [
  { value: '%Y-%m-%d', label: 'YYYY-MM-DD' },
  { value: '%d/%m/%Y', label: 'DD/MM/YYYY' },
  { value: '%m/%d/%Y', label: 'MM/DD/YYYY' },
];
const datetimeFormatPresets = [
  ...dateFormatPresets,
  { value: '%Y-%m-%d %H:%M:%S', label: 'YYYY-MM-DD HH:MM:SS' },
];

export function getDateFormatPresets(includeTime: boolean) {
  return includeTime ? datetimeFormatPresets : dateFormatPresets;
}

export function dateFormatInputValue(format: string | undefined): string {
  return DATE_FORMATS.find(f => f.value === format)?.pattern ?? format ?? '';
}
