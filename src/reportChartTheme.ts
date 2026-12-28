import { createContext } from 'react';

export const ChartTheme = createContext<{ theme?: string; accent?: string }>({});
