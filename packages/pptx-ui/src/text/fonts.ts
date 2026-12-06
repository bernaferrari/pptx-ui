export const SYSTEM_FONTS = new Set([
  "Liberation Sans",
  "Liberation Serif",
  "Liberation Mono",
  "Arial",
  "Helvetica",
  "Calibri",
  "Aptos",
  "Times New Roman",
  "Georgia",
  "Courier New",
  "Courier",
  "Cambria",
  "Consolas",
]);

export const DEFAULT_FONT_ALIASES: Readonly<Record<string, string>> = {
  Arial: "Liberation Sans",
  Helvetica: "Liberation Sans",
  Calibri: "Liberation Sans",
  Aptos: "Liberation Sans",
  "Times New Roman": "Liberation Serif",
  Georgia: "Liberation Serif",
  "Courier New": "Liberation Mono",
  Courier: "Liberation Mono",
};

export interface ResolvedFontFamily {
  readonly requested: string;
  readonly used: string;
  readonly substituted: boolean;
  readonly missing: boolean;
}

export function resolveFontFamily(
  requested: string,
  aliases: Readonly<Record<string, string>> = DEFAULT_FONT_ALIASES,
): ResolvedFontFamily {
  const alias = Object.hasOwn(aliases, requested) ? aliases[requested] : undefined;
  if (alias && alias !== requested) {
    return { requested, used: alias, substituted: true, missing: false };
  }
  if (SYSTEM_FONTS.has(requested)) {
    return { requested, used: requested, substituted: false, missing: false };
  }
  return {
    requested,
    used: aliases.Arial ?? "Liberation Sans",
    substituted: true,
    missing: true,
  };
}
