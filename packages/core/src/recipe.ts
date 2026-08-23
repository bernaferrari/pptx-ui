export type StyleObject = Record<string, unknown>;

export interface RecipeDefinition<Variants extends Record<string, Record<string, StyleObject>>> {
  base?: StyleObject;
  variants?: Variants;
  defaultVariants?: Partial<{ [K in keyof Variants]: keyof Variants[K] }>;
  compoundVariants?: Array<{
    when: Partial<{ [K in keyof Variants]: keyof Variants[K] }>;
    style: StyleObject;
  }>;
}

export type RecipeSelection<Variants extends Record<string, Record<string, StyleObject>>> = Partial<{
  [K in keyof Variants]: keyof Variants[K];
}>;

function mergeStyle(...styles: Array<StyleObject | undefined>): StyleObject {
  return Object.assign({}, ...styles.filter(Boolean));
}

export function defineRecipe<const Variants extends Record<string, Record<string, StyleObject>>>(
  definition: RecipeDefinition<Variants>,
) {
  return (selection: RecipeSelection<Variants> = {}): StyleObject => {
    const selected = { ...(definition.defaultVariants ?? {}), ...selection } as RecipeSelection<Variants>;
    const variantStyles: StyleObject[] = [];
    for (const [variantName, variantValue] of Object.entries(selected)) {
      if (variantValue === undefined) continue;
      const group = definition.variants?.[variantName];
      const style = group?.[String(variantValue)];
      if (style) variantStyles.push(style);
    }
    const compounds = (definition.compoundVariants ?? [])
      .filter((compound) =>
        Object.entries(compound.when).every(([key, value]) => selected[key] === value),
      )
      .map((compound) => compound.style);
    return mergeStyle(definition.base, ...variantStyles, ...compounds);
  };
}
