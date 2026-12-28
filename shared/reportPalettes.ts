// Keys mirror d3-scale-chromatic exports. The worker only needs this catalogue.
export const reportPalettes = {
  'Categories': {
    Tableau10: 'Tableau 10', Category10: 'D3 Category10', Observable10: 'Observable 10',
    Accent: 'Accent', Dark2: 'Dark2', Paired: 'Paired', Pastel1: 'Pastel1', Pastel2: 'Pastel2',
    Set1: 'Set1', Set2: 'Set2', Set3: 'Set3',
  },
  'Single hue': {
    Blues: 'Blues', Greens: 'Greens', Greys: 'Greys', Oranges: 'Oranges', Purples: 'Purples', Reds: 'Reds',
  },
  'Multi-hue': {
    BuGn: 'Blue–Green', BuPu: 'Blue–Purple', GnBu: 'Green–Blue', OrRd: 'Orange–Red',
    PuBu: 'Purple–Blue', PuBuGn: 'Purple–Blue–Green', PuRd: 'Purple–Red', RdPu: 'Red–Purple',
    YlGn: 'Yellow–Green', YlGnBu: 'Yellow–Green–Blue', YlOrBr: 'Yellow–Orange–Brown', YlOrRd: 'Yellow–Orange–Red',
  },
  'Diverging': {
    BrBG: 'Brown–Blue–Green', PRGn: 'Purple–Green', PiYG: 'Pink–Yellow–Green', PuOr: 'Purple–Orange',
    RdBu: 'Red–Blue', RdGy: 'Red–Grey', RdYlBu: 'Red–Yellow–Blue', RdYlGn: 'Red–Yellow–Green', Spectral: 'Spectral',
  },
} as const;

type Groups = typeof reportPalettes;
export type ReportPalette = { [K in keyof Groups]: keyof Groups[K] }[keyof Groups];
export const defaultReportPalette: ReportPalette = 'Tableau10';

const names = new Set(Object.values(reportPalettes).flatMap(group => Object.keys(group)));
export function isReportPalette(value: unknown): value is ReportPalette {
  return typeof value === 'string' && names.has(value);
}
