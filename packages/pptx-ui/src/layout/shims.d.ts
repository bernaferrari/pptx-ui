declare module "yoga-layout/load" {
  export interface YogaLayoutResult {
    readonly left: number;
    readonly right: number;
    readonly top: number;
    readonly bottom: number;
    readonly width: number;
    readonly height: number;
  }

  export interface YogaConfig {
    free(): void;
    setPointScaleFactor(factor: number): void;
    setUseWebDefaults(useWebDefaults: boolean): void;
  }

  export interface YogaNode {
    calculateLayout(width: number | "auto" | undefined, height: number | "auto" | undefined, direction?: number): void;
    free(): void;
    freeRecursive(): void;
    getChildCount(): number;
    getComputedLayout(): YogaLayoutResult;
    insertChild(child: YogaNode, index: number): void;
    setAlignItems(value: number): void;
    setAlignSelf(value: number): void;
    setBoxSizing?(value: number): void;
    setFlexBasis(value: number | "auto" | `${number}%` | undefined): void;
    setFlexBasisPercent(value: number | undefined): void;
    setFlexDirection(value: number): void;
    setFlexGrow(value: number | undefined): void;
    setFlexShrink(value: number | undefined): void;
    setGap?(gutter: number, value: number | `${number}%` | undefined): unknown;
    setHeight(value: number | "auto" | `${number}%` | undefined): void;
    setHeightPercent(value: number | undefined): void;
    setJustifyContent(value: number): void;
    setMargin(edge: number, value: number | "auto" | `${number}%` | undefined): void;
    setMaxHeight(value: number | `${number}%` | undefined): void;
    setMaxHeightPercent(value: number | undefined): void;
    setMaxWidth(value: number | `${number}%` | undefined): void;
    setMaxWidthPercent(value: number | undefined): void;
    setMeasureFunc(
      callback: (
        width: number,
        widthMode: number,
        height: number,
        heightMode: number,
      ) => { width: number; height: number },
    ): void;
    setMinHeight(value: number | `${number}%` | undefined): void;
    setMinHeightPercent(value: number | undefined): void;
    setMinWidth(value: number | `${number}%` | undefined): void;
    setMinWidthPercent(value: number | undefined): void;
    setBorder(edge: number, value: number): void;
    setPadding(edge: number, value: number | `${number}%` | undefined): void;
    setPosition(edge: number, value: number | `${number}%` | undefined): void;
    setPositionPercent(edge: number, value: number | undefined): void;
    setPositionType(value: number): void;
    setWidth(value: number | "auto" | `${number}%` | undefined): void;
    setWidthPercent(value: number | undefined): void;
  }

  export interface Yoga {
    readonly Config: { create(): YogaConfig };
    readonly Node: { create(config?: YogaConfig): YogaNode };
    readonly [constant: string]: unknown;
  }

  export function loadYoga(): Promise<Yoga>;
}
