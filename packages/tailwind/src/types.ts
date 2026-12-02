import type {
  ColorValue,
  Dimension,
  FontValue,
  PrimitiveType,
  RadiusValue,
  ShadowValue,
  TextStyle,
  ThemeOverride,
} from "@pptx-ui/core";

export type TailwindFontSizeValue =
  | number
  | readonly [
      number,
      {
        readonly lineHeight?: number;
        readonly letterSpacing?: number;
      },
    ];

export interface TailwindThemeConfig {
  readonly colors?: Readonly<Record<string, ColorValue>>;
  /** Numeric values are canonical PowerPoint points. */
  readonly spacing?: Readonly<Record<string, number>>;
  readonly sizing?: Readonly<Record<string, Dimension>>;
  readonly fontFamily?: Readonly<Record<string, FontValue>>;
  readonly fontSize?: Readonly<Record<string, TailwindFontSizeValue>>;
  readonly fontWeight?: Readonly<Record<string, number>>;
  readonly lineHeight?: Readonly<Record<string, number>>;
  /** Numeric values are canonical PowerPoint points. */
  readonly letterSpacing?: Readonly<Record<string, number>>;
  readonly borderRadius?: Readonly<Record<string, RadiusValue>>;
  readonly boxShadow?: Readonly<Record<string, ShadowValue>>;
  readonly opacity?: Readonly<Record<string, number>>;
  readonly zIndex?: Readonly<Record<string, number>>;
  readonly rotate?: Readonly<Record<string, number>>;
}

export interface TailwindPreset {
  readonly name: string;
  readonly theme?: TailwindThemeConfig;
  /** Custom utility aliases, expanded before compilation. */
  readonly aliases?: Readonly<Record<string, string>>;
  /** Source-owned utility definitions for project-specific presentation patterns. */
  readonly utilities?: Readonly<Record<string, Readonly<TextStyle>>>;
}

export type UnsupportedUtilityMode = "error" | "ignore";

export interface TailwindConfig {
  /** Base semantic theme for the wrapped Deck. Explicit deck overrides win. */
  readonly deckTheme?: ThemeOverride;
  /** The presentation preset is included automatically unless this is false. */
  readonly includeDefaultPreset?: boolean;
  readonly presets?: readonly TailwindPreset[];
  readonly theme?: TailwindThemeConfig & { readonly extend?: TailwindThemeConfig };
  readonly aliases?: Readonly<Record<string, string>>;
  readonly utilities?: Readonly<Record<string, Readonly<TextStyle>>>;
  readonly unsupported?: UnsupportedUtilityMode;
  readonly onDiagnostic?: (diagnostic: TailwindDiagnostic) => void;
}

export interface TailwindDiagnostic {
  readonly severity: "error" | "warning";
  readonly code: "unknown-utility" | "unsupported-variant" | "invalid-value" | "invalid-target" | "alias-cycle";
  readonly className: string;
  readonly message: string;
  readonly nodeType?: PrimitiveType;
  readonly path?: string;
}

export interface UtilityCompileContext {
  readonly nodeType?: PrimitiveType;
  readonly path?: string;
}

export interface CompiledUtilities {
  readonly style: TextStyle;
  /** Non-style primitive props such as Image.fit. Explicit JSX props win later. */
  readonly props: Readonly<Record<string, unknown>>;
  readonly diagnostics: readonly TailwindDiagnostic[];
}

export interface ResolvedTailwindTheme {
  readonly colors: Readonly<Record<string, ColorValue>>;
  readonly spacing: Readonly<Record<string, number>>;
  readonly sizing: Readonly<Record<string, Dimension>>;
  readonly fontFamily: Readonly<Record<string, FontValue>>;
  readonly fontSize: Readonly<Record<string, TailwindFontSizeValue>>;
  readonly fontWeight: Readonly<Record<string, number>>;
  readonly lineHeight: Readonly<Record<string, number>>;
  readonly letterSpacing: Readonly<Record<string, number>>;
  readonly borderRadius: Readonly<Record<string, RadiusValue>>;
  readonly boxShadow: Readonly<Record<string, ShadowValue>>;
  readonly opacity: Readonly<Record<string, number>>;
  readonly zIndex: Readonly<Record<string, number>>;
  readonly rotate: Readonly<Record<string, number>>;
}

export interface ResolvedTailwindConfig {
  readonly deckTheme?: ThemeOverride;
  readonly resolved: true;
  readonly theme: ResolvedTailwindTheme;
  readonly aliases: Readonly<Record<string, string>>;
  readonly utilities: Readonly<Record<string, Readonly<TextStyle>>>;
  readonly unsupported: UnsupportedUtilityMode;
  readonly onDiagnostic?: (diagnostic: TailwindDiagnostic) => void;
}
