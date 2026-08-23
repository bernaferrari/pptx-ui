export interface PlacementSnapshot {
  readonly nodeId: string;
  readonly priorStyle: Readonly<Record<string, unknown>>;
}

export interface PlacementMemory {
  snapshotOnFirstPlace(nodeId: string, currentStyle: Readonly<Record<string, unknown>>): boolean;
  priorStyle(nodeId: string): Readonly<Record<string, unknown>> | undefined;
  clear(nodeId: string): void;
  replaceAll(snapshots: Readonly<Record<string, Readonly<Record<string, unknown>>>>): void;
  toRecord(): Readonly<Record<string, Readonly<Record<string, unknown>>>>;
}

export function createPlacementMemory(
  initial: Readonly<Record<string, Readonly<Record<string, unknown>>>> = {},
): PlacementMemory {
  const snapshots = new Map<string, Readonly<Record<string, unknown>>>(Object.entries(initial));
  return {
    snapshotOnFirstPlace(nodeId, currentStyle) {
      if (snapshots.has(nodeId)) return false;
      snapshots.set(nodeId, Object.freeze({ ...currentStyle }));
      return true;
    },
    priorStyle(nodeId) {
      return snapshots.get(nodeId);
    },
    clear(nodeId) {
      snapshots.delete(nodeId);
    },
    replaceAll(next) {
      snapshots.clear();
      for (const [nodeId, style] of Object.entries(next)) snapshots.set(nodeId, Object.freeze({ ...style }));
    },
    toRecord() {
      return Object.freeze(Object.fromEntries(snapshots));
    },
  };
}
