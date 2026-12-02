import { existsSync, watch, type FSWatcher } from "node:fs";
import { basename, dirname } from "node:path";

/**
 * Watch directories so atomic editor saves do not detach a file's inode
 * watcher. Track the nearest existing ancestor of unresolved imports as well.
 */
export class PreviewSourceWatchers {
  private readonly watchers = new Map<string, { watcher: FSWatcher; directory: string }>();
  private lastGood = new Set<string>();
  private discovered = new Set<string>();

  constructor(private readonly onChange: () => void) {}

  track(file: string): void {
    this.discovered.add(file);
    let child = file;
    let directory = dirname(child);
    while (!existsSync(directory) && directory !== dirname(directory)) {
      child = directory;
      directory = dirname(child);
    }
    const existing = this.watchers.get(file);
    if (existing?.directory === directory) return;
    const name = basename(child);
    const watcher = watch(directory, (_, changed) => {
      if (changed === null || changed === name) this.onChange();
    });
    existing?.watcher.close();
    this.watchers.set(file, { watcher, directory });
  }

  finish(loaded: boolean): void {
    if (loaded) this.lastGood = this.discovered;
    for (const [file, { watcher }] of this.watchers) {
      if (this.lastGood.has(file) || this.discovered.has(file)) continue;
      watcher.close();
      this.watchers.delete(file);
    }
    this.discovered = new Set();
  }

  close(): void {
    for (const { watcher } of this.watchers.values()) watcher.close();
    this.watchers.clear();
  }
}
