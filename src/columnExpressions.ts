import type { DateFeature } from './types';
import { differenceInCalendarWeeks } from 'date-fns/differenceInCalendarWeeks';
import { getDayOfYear } from 'date-fns/getDayOfYear';
import { getWeekOfMonth } from 'date-fns/getWeekOfMonth';
import { parseISO } from 'date-fns/parseISO';
import { startOfYear } from 'date-fns/startOfYear';

export interface ColumnPath {
  path: string;
  label: string;
  type?: string;
}

export const DATE_FEATURES: { value: DateFeature; label: string; description?: string }[] = [
  { value: 'year', label: 'Year' },
  { value: 'quarter', label: 'Quarter' },
  { value: 'yearmonth', label: 'Year-Month' },
  { value: 'month', label: 'Month name' },
  { value: 'monthshort', label: 'Month name short' },
  { value: 'monthnum', label: 'Month number' },
  { value: 'week', label: 'Week of year', description: 'Sunday-start calendar weeks. Week 1 contains January 1.' },
  { value: 'weekofmonth', label: 'Week of month', description: 'Sunday-start calendar weeks (1–6). Week 1 contains the first day of the month.' },
  { value: 'dayofweek', label: 'Day of week' },
  { value: 'day', label: 'Day of month' },
  { value: 'monthday', label: 'Month and day', description: 'Aligns dates across years. Group by Year to compare years side by side. February 29 has its own position.' },
  { value: 'dayofyear', label: 'Day of year', description: 'January 1 is day 1. Leap years have 366 days.' },
  { value: 'hour', label: 'Hour' },
];

export function getColumnTransformations(type?: string) {
  if (type !== 'date' && type !== 'datetime') return [];
  return type === 'date' ? DATE_FEATURES.filter(feature => feature.value !== 'hour') : DATE_FEATURES;
}

export function parseColumnExpression(expression: string): { col: string; feature: DateFeature | null } {
  const separator = expression.lastIndexOf(':');
  const feature = expression.slice(separator + 1);
  if (separator < 0 || !DATE_FEATURES.some(option => option.value === feature)) {
    return { col: expression, feature: null };
  }
  return { col: expression.slice(0, separator), feature: feature as DateFeature };
}

export function stripFeature(expression: string): string {
  return parseColumnExpression(expression).col;
}

export function getFeature(expression: string): DateFeature | undefined {
  return parseColumnExpression(expression).feature ?? undefined;
}

export function formatColumnExpression(expression: string, columns: ColumnPath[]): string {
  const { col, feature } = parseColumnExpression(expression);
  const label = columns.find(column => column.path === col)?.label ?? col;
  return feature ? `${label} → ${DATE_FEATURES.find(option => option.value === feature)!.label}` : label;
}

const MONTH_NAME_FORMAT = new Intl.DateTimeFormat(undefined, { month: 'long' });
const SHORT_MONTH_NAME_FORMAT = new Intl.DateTimeFormat(undefined, { month: 'short' });
const WEEKDAY_NAME_FORMAT = new Intl.DateTimeFormat(undefined, { weekday: 'long' });
const MONTH_DAY_FORMAT = new Intl.DateTimeFormat(undefined, { month: 'short', day: 'numeric', timeZone: 'UTC' });
// A leap year gives February 29 its own position and keeps March 1 aligned across years.
export const MONTH_DAY_YEAR = 2000;

export function isIntegerDateFeature(feature?: DateFeature | null): boolean {
  return feature === 'year' || feature === 'monthnum' || feature === 'week' || feature === 'weekofmonth'
    || feature === 'day' || feature === 'dayofyear';
}

export function formatMonthDay(value: string | number): string {
  // Filters and pivot dimensions store keys as strings.
  return value !== '' && Number.isFinite(Number(value)) ? MONTH_DAY_FORMAT.format(Number(value)) : String(value);
}

export function applyDateFeature(raw: string, feature: DateFeature): string | number {
  if (!raw.trim()) return '';
  const date = /^\d{4}-\d{2}-\d{2}$/.test(raw) ? parseISO(raw) : new Date(raw);
  if (isNaN(date.getTime())) return raw;
  switch (feature) {
    case 'year': return date.getFullYear();
    case 'quarter': return `Q${Math.ceil((date.getMonth() + 1) / 3)}`;
    case 'yearmonth': return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-01`;
    case 'month': return MONTH_NAME_FORMAT.format(date);
    case 'monthshort': return SHORT_MONTH_NAME_FORMAT.format(date);
    case 'monthnum': return date.getMonth() + 1;
    case 'week': return differenceInCalendarWeeks(date, startOfYear(date), { weekStartsOn: 0 }) + 1;
    case 'weekofmonth': return getWeekOfMonth(date, { weekStartsOn: 0 });
    case 'dayofweek': return WEEKDAY_NAME_FORMAT.format(date);
    case 'day': return date.getDate();
    case 'monthday': return Date.UTC(MONTH_DAY_YEAR, date.getMonth(), date.getDate());
    case 'dayofyear': return getDayOfYear(date);
    case 'hour': return String(date.getHours()).padStart(2, '0') + ':00';
  }
}

export function applyColumnExpression(raw: string, expression: string): string | number {
  const { feature } = parseColumnExpression(expression);
  return feature ? applyDateFeature(raw, feature) : raw;
}
