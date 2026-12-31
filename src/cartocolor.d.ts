// cartocolor ships JavaScript only. Each numeric key selects a published class count.
declare module 'cartocolor' {
  type Scheme = { [count: number]: string[]; tags: string[] };
  export const cb_RdYlGn: Scheme, cb_RdBu: Scheme, cb_PRGn: Scheme, cb_PuOr: Scheme;
  export const cb_Blues: Scheme, cb_Greens: Scheme, cb_Oranges: Scheme, cb_Purples: Scheme, cb_Reds: Scheme;
  export const cb_Accent: Scheme, cb_Dark2: Scheme, cb_Paired: Scheme, cb_Pastel1: Scheme;
  export const cb_Pastel2: Scheme, cb_Set1: Scheme, cb_Set2: Scheme, cb_Set3: Scheme;
  export const DarkMint: Scheme, Teal: Scheme, BluGrn: Scheme, Emrld: Scheme, Mint: Scheme;
  export const BluYl: Scheme, TealGrn: Scheme, ag_GrnYl: Scheme;
  export const RedOr: Scheme, OrYel: Scheme, Peach: Scheme, PinkYl: Scheme;
  export const Sunset: Scheme, SunsetDark: Scheme, ag_Sunset: Scheme;
  export const Burg: Scheme, BurgYl: Scheme, Magenta: Scheme, Purp: Scheme, PurpOr: Scheme, BrwnYl: Scheme;
  export const Prism: Scheme, Antique: Scheme, Bold: Scheme, Pastel: Scheme, Safe: Scheme, Vivid: Scheme;
  export const ArmyRose: Scheme, Earth: Scheme, Fall: Scheme, Geyser: Scheme;
  export const TealRose: Scheme, Temps: Scheme, Tropic: Scheme;
}
