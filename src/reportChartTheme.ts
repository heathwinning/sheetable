import { createContext } from 'react';
import { defaultReportPalette, type ReportPalette } from '../shared/reportPalettes';

export const ChartPalette = createContext<ReportPalette>(defaultReportPalette);
