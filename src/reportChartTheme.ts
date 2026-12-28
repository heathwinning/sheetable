import { createContext } from 'react';
import { defaultReportPalette, type ReportPalette } from '../shared/reportPalettes';
import type { ReportDirection } from './types';

export const ChartPalette = createContext<ReportPalette>(defaultReportPalette);
export const ChartDirection = createContext<ReportDirection>('normal');
