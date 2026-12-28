// The worker validates palette keys without loading the colour libraries.
export const reportPalettes = {
  'Cool': {
    DarkMint: 'Dark mint', Teal: 'Teal', BluGrn: 'Blue green', Emrld: 'Emerald',
    Mint: 'Mint', BluYl: 'Blue yellow', TealGrn: 'Teal green', ag_GrnYl: 'Green–yellow aggregation',
  },
  'Warm': {
    RedOr: 'Red orange', OrYel: 'Orange yellow', Peach: 'Peach', PinkYl: 'Pink yellow',
    Sunset: 'Sunset', SunsetDark: 'Dark sunset', ag_Sunset: 'Sunset aggregation',
  },
  'Purple and pink': {
    Burg: 'Burgundy', BurgYl: 'Burgundy yellow', Magenta: 'Magenta', Purp: 'Purple', PurpOr: 'Purple orange',
  },
  'Earthy': {
    BrwnYl: 'Brown yellow',
  },
  'Categories': {
    Prism: 'Prism', Antique: 'Antique', Bold: 'Bold', Pastel: 'Pastel', Safe: 'Safe', Vivid: 'Vivid',
  },
  'Diverging': {
    ArmyRose: 'Army rose', Earth: 'Earth', Fall: 'Fall', Geyser: 'Geyser',
    TealRose: 'Teal rose', Temps: 'Temps', Tropic: 'Tropic',
  },
} as const;

type Groups = typeof reportPalettes;
export type ReportPalette = { [K in keyof Groups]: keyof Groups[K] }[keyof Groups];
export const defaultReportPalette: ReportPalette = 'Prism';

const names = new Set(Object.values(reportPalettes).flatMap(group => Object.keys(group)));
export function isReportPalette(value: unknown): value is ReportPalette {
  return typeof value === 'string' && names.has(value);
}
