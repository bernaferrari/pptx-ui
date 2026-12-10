import type { Frame, LayoutDeck, LayoutNode } from "./types.js";

export interface LayoutSnapshotNode {
  readonly id: string;
  readonly type: LayoutNode["type"];
  readonly role?: string;
  readonly zIndex?: number;
  readonly frame: Frame;
  readonly text?: {
    readonly value: string;
    readonly lines: readonly string[];
    readonly fontFamily: string;
    readonly fontSize: number;
    readonly overflowed: boolean;
    readonly truncated: boolean;
  };
  readonly children: readonly LayoutSnapshotNode[];
}

export interface LayoutSnapshotSlide {
  readonly id: string;
  readonly title?: string;
  readonly background: string;
  /** Set when the slide is hidden; viewers usually leave it out of PDF exports. */
  readonly hidden?: true;
  /**
   * Number of click-to-reveal steps. Profiles other than `native` export one
   * extra slide per step before the fully revealed slide.
   */
  readonly revealSteps?: number;
  readonly nodes: readonly LayoutSnapshotNode[];
}

export interface LayoutSnapshot {
  readonly format: "pptx-ui-layout-snapshot/v0.1";
  readonly deckId: string;
  readonly sourceRevision: string;
  readonly size: { readonly width: number; readonly height: number };
  readonly compatibility: LayoutDeck["compatibility"];
  readonly slides: readonly LayoutSnapshotSlide[];
}

export interface SnapshotOptions {
  readonly precision?: number;
}

function round(value: number, precision: number): number {
  const factor = 10 ** precision;
  return Math.round(value * factor) / factor;
}

function snapshotFrame(frame: Frame, precision: number): Frame {
  return {
    x: round(frame.x, precision),
    y: round(frame.y, precision),
    width: round(frame.width, precision),
    height: round(frame.height, precision),
  };
}

function snapshotNode(node: LayoutNode, precision: number): LayoutSnapshotNode {
  return {
    id: node.id,
    type: node.type,
    ...(node.role === undefined ? {} : { role: node.role }),
    ...(node.style.zIndex === undefined ? {} : { zIndex: node.style.zIndex }),
    frame: snapshotFrame(node.frame, precision),
    ...(node.text === undefined
      ? {}
      : {
          text: {
            value: node.text.text,
            lines: node.text.lines,
            fontFamily: node.text.fontFamily,
            fontSize: round(node.text.fontSize, precision),
            overflowed: node.text.overflowed,
            truncated: node.text.truncated,
          },
        }),
    children: node.children.map((child) => snapshotNode(child, precision)),
  };
}

export function createLayoutSnapshot(deck: LayoutDeck, options: SnapshotOptions = {}): LayoutSnapshot {
  const precision = options.precision ?? 2;
  return {
    format: "pptx-ui-layout-snapshot/v0.1",
    deckId: deck.id,
    sourceRevision: deck.sourceRevision,
    size: {
      width: round(deck.size.width, precision),
      height: round(deck.size.height, precision),
    },
    compatibility: deck.compatibility,
    slides: deck.slides.map((slide) => ({
      id: slide.id,
      ...(slide.title === undefined ? {} : { title: slide.title }),
      background: slide.background,
      ...(slide.hidden ? { hidden: true as const } : {}),
      ...(slide.reveals?.length ? { revealSteps: slide.reveals.length } : {}),
      nodes: slide.nodes.map((node) => snapshotNode(node, precision)),
    })),
  };
}
