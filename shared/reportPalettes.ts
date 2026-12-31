// The worker validates palette keys without loading the colour libraries.
export const reportPalettes = {
  'Sequential': {
    BluYl: 'Blue yellow', BrwnYl: 'Brown yellow', Emrld: 'Emerald',
    Magenta: 'Magenta', PurpOr: 'Purple orange', Teal: 'Teal', Sunset: 'Sunset',
    cb_Blues: 'ColorBrewer blues', cb_Greens: 'ColorBrewer greens',
    cb_Oranges: 'ColorBrewer oranges', cb_Purples: 'ColorBrewer purples',
    cb_Reds: 'ColorBrewer reds',
  },
  'Categories': {
    Prism: 'Prism', Antique: 'Antique', Bold: 'Bold', Pastel: 'Pastel', Safe: 'Safe', Vivid: 'Vivid',
    cb_Accent: 'ColorBrewer accent', cb_Dark2: 'ColorBrewer dark 2',
    cb_Paired: 'ColorBrewer paired', cb_Pastel1: 'ColorBrewer pastel 1',
    cb_Pastel2: 'ColorBrewer pastel 2', cb_Set1: 'ColorBrewer set 1',
    cb_Set2: 'ColorBrewer set 2', cb_Set3: 'ColorBrewer set 3',
  },
  'Diverging': {
    ArmyRose: 'Army rose', Earth: 'Earth', TealRose: 'Teal rose',
    Temps: 'Temps', Tropic: 'Tropic',
  },
} as const;

type Groups = typeof reportPalettes;
export type ReportPalette = { [K in keyof Groups]: keyof Groups[K] }[keyof Groups];
export const defaultReportPalette: ReportPalette = 'Prism';

const names = new Set(Object.values(reportPalettes).flatMap(group => Object.keys(group)));
export function isReportPalette(value: unknown): value is ReportPalette {
  return typeof value === 'string' && names.has(value);
}
