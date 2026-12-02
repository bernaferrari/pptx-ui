import type { DeckPatch } from "./operations.js";
import type { DeckSpec } from "./deckspec.js";

export type PatternLiteralValue = string | number | boolean;

export type PatternSourceEdit =
  | {
      readonly kind: "prop";
      readonly prop: string;
      readonly current: PatternLiteralValue;
      readonly next: PatternLiteralValue;
    }
  | {
      readonly kind: "array-item-field";
      readonly prop: string;
      readonly itemId: string;
      readonly field: string;
      readonly current: PatternLiteralValue | undefined;
      readonly next: PatternLiteralValue;
    }
  | {
      readonly kind: "array-item-remove";
      readonly prop: string;
      readonly itemId: string;
      readonly current: Readonly<Record<string, PatternLiteralValue>>;
    }
  | {
      readonly kind: "array-item-insert";
      readonly prop: string;
      readonly item: Readonly<Record<string, PatternLiteralValue>>;
      readonly index?: number;
    };

export interface PatternSourceEditPlan {
  readonly invocationId: string;
  readonly edits: readonly PatternSourceEdit[];
}

/**
 * A component-owned, declarative mapping from semantic patch operations to
 * literal invocation fields. It never receives an AST and cannot read files.
 */
export interface PatternSourceEditAdapter {
  readonly id: string;
  readonly version: number;
  readonly component: string;
  mapPatch(document: DeckSpec, patch: DeckPatch): PatternSourceEditPlan | undefined;
}
