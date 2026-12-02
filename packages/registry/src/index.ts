import { access, lstat, mkdir, readFile, realpath, writeFile } from "node:fs/promises";
import { dirname, isAbsolute, relative, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import {
  REGISTRY_SCHEMA_VERSION,
  type InstallRegistryOptions,
  type InstallRegistryResult,
  type InstalledRegistryFile,
  type RegistryFile,
  type RegistryIndex,
  type RegistryItem,
  type RegistryValidationResult,
} from "./types.js";

export * from "./types.js";

function isHttp(value: string): boolean {
  return /^https?:\/\//iu.test(value);
}

function baseOf(location: string): string {
  if (isHttp(location)) return new URL(".", location).href;
  if (location.startsWith("file:")) return pathToFileURL(dirname(fileURLToPath(location))).href;
  return dirname(resolve(location));
}

function resolveLocation(base: string, child: string): string {
  if (isHttp(base)) {
    if (child.startsWith("file:") || (!isHttp(child) && /^[a-z][a-z\d+.-]*:/iu.test(child))) {
      throw new Error(`Remote registries may only reference HTTPS resources: ${child}`);
    }
    const location = new URL(child, base.endsWith("/") ? base : `${base}/`);
    if (!isHttp(location.href) || location.origin !== new URL(base).origin) {
      throw new Error(`Remote registry reference must stay on ${new URL(base).origin}: ${child}`);
    }
    return location.href;
  }
  if (base.startsWith("file:")) {
    if (isHttp(child) || child.startsWith("file:") || isAbsolute(child) || /^[a-z][a-z\d+.-]*:/iu.test(child)) {
      throw new Error(`Local registries only accept relative source paths: ${child}`);
    }
    return new URL(child, base.endsWith("/") ? base : `${base}/`).href;
  }
  if (isHttp(child) || child.startsWith("file:") || isAbsolute(child) || /^[a-z][a-z\d+.-]*:/iu.test(child)) {
    throw new Error(`Local registries only accept relative source paths: ${child}`);
  }
  return resolve(base, child);
}

async function readLocation(location: string): Promise<Uint8Array> {
  if (isHttp(location)) {
    const response = await fetch(location, { redirect: "error" });
    if (!response.ok) throw new Error(`Registry request failed (${response.status}) for ${location}.`);
    const length = response.headers.get("content-length");
    const declaredLength = length === null ? undefined : Number(length);
    if (declaredLength !== undefined && (!Number.isSafeInteger(declaredLength) || declaredLength > 10 * 1024 * 1024)) {
      throw new Error(`Registry response is too large for ${location}.`);
    }
    const reader = response.body?.getReader();
    if (!reader) {
      const bytes = new Uint8Array(await response.arrayBuffer());
      if (bytes.byteLength > 10 * 1024 * 1024) throw new Error(`Registry response is too large for ${location}.`);
      return bytes;
    }
    const chunks: Uint8Array[] = [];
    let total = 0;
    try {
      while (true) {
        const next = await reader.read();
        if (next.done) break;
        total += next.value.byteLength;
        if (total > 10 * 1024 * 1024) throw new Error(`Registry response is too large for ${location}.`);
        chunks.push(next.value);
      }
    } finally {
      reader.releaseLock();
    }
    const bytes = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      bytes.set(chunk, offset);
      offset += chunk.byteLength;
    }
    return bytes;
  }
  const path = location.startsWith("file:") ? fileURLToPath(location) : resolve(location);
  return readFile(path);
}

async function readJson<T>(location: string): Promise<T> {
  const bytes = await readLocation(location);
  try {
    return JSON.parse(new TextDecoder().decode(bytes)) as T;
  } catch (error) {
    throw new Error(`Invalid JSON in ${location}: ${error instanceof Error ? error.message : String(error)}`, {
      cause: error,
    });
  }
}

function nonEmptyString(value: unknown, field: string): asserts value is string {
  if (typeof value !== "string" || value.trim().length === 0) throw new Error(`${field} must be a non-empty string.`);
}

function validateFile(file: RegistryFile, index: number): void {
  nonEmptyString(file.path, `files[${index}].path`);
  nonEmptyString(file.target, `files[${index}].target`);
  nonEmptyString(file.type, `files[${index}].type`);
  if (isAbsolute(file.target) || file.target.split(/[\\/]/u).includes("..")) {
    throw new Error(`files[${index}].target must stay inside the project root: ${file.target}`);
  }
}

export function validateRegistryItem(value: unknown): asserts value is RegistryItem {
  if (typeof value !== "object" || value === null) throw new Error("Registry item must be an object.");
  const item = value as Partial<RegistryItem>;
  if (item.schemaVersion !== REGISTRY_SCHEMA_VERSION)
    throw new Error(`Unsupported registry item schemaVersion: ${String(item.schemaVersion)}`);
  nonEmptyString(item.name, "name");
  nonEmptyString(item.title, "title");
  nonEmptyString(item.description, "description");
  nonEmptyString(item.type, "type");
  if (!Array.isArray(item.files) || item.files.length === 0)
    throw new Error("files must contain at least one registry file.");
  item.files.forEach(validateFile);
}

export function validateRegistryIndex(value: unknown): asserts value is RegistryIndex {
  if (typeof value !== "object" || value === null) throw new Error("Registry index must be an object.");
  const registry = value as Partial<RegistryIndex>;
  if (registry.schemaVersion !== REGISTRY_SCHEMA_VERSION)
    throw new Error(`Unsupported registry schemaVersion: ${String(registry.schemaVersion)}`);
  nonEmptyString(registry.name, "name");
  if (!Array.isArray(registry.items)) throw new Error("items must be an array.");
  const names = new Set<string>();
  registry.items.forEach((entry, index) => {
    nonEmptyString(entry.name, `items[${index}].name`);
    nonEmptyString(entry.path, `items[${index}].path`);
    if (names.has(entry.name)) throw new Error(`Duplicate registry item: ${entry.name}`);
    names.add(entry.name);
  });
}

export async function loadRegistryItem(location: string): Promise<RegistryItem> {
  const value = await readJson<unknown>(location);
  validateRegistryItem(value);
  return value;
}

export async function loadRegistryIndex(location: string): Promise<RegistryIndex> {
  const value = await readJson<unknown>(location);
  validateRegistryIndex(value);
  return value;
}

async function exists(path: string): Promise<boolean> {
  try {
    await access(path);
    return true;
  } catch {
    return false;
  }
}

function assertInside(root: string, target: string): void {
  const difference = relative(root, target);
  if (difference.startsWith("..") || isAbsolute(difference))
    throw new Error(`Registry target escapes project root: ${target}`);
}

async function assertTargetInside(root: string, target: string): Promise<void> {
  const rootPath = resolve(root);
  const existing = await (async (): Promise<string> => {
    let current = target;
    while (true) {
      try {
        await lstat(current);
        return current;
      } catch {
        const parent = dirname(current);
        if (parent === current) return current;
        current = parent;
      }
    }
  })();
  const realRoot = await realpath(rootPath).catch(() => rootPath);
  const realExisting = await realpath(existing).catch(() => existing);
  assertInside(realRoot, realExisting);
  const stat = await lstat(target).catch(() => undefined);
  if (stat?.isSymbolicLink()) throw new Error(`Refusing to overwrite symbolic-link registry target: ${target}`);
}

async function installItem(
  item: RegistryItem,
  itemLocation: string,
  options: InstallRegistryOptions,
): Promise<{ files: InstalledRegistryFile[]; writes: Array<{ target: string; bytes: Uint8Array }> }> {
  const projectRoot = resolve(options.projectRoot);
  const sourceBase = baseOf(itemLocation);
  const results: InstalledRegistryFile[] = [];
  const writes: Array<{ target: string; bytes: Uint8Array }> = [];

  for (const file of item.files) {
    const source = resolveLocation(sourceBase, file.path);
    const target = resolve(projectRoot, file.target);
    assertInside(projectRoot, target);
    await assertTargetInside(projectRoot, target);
    const sourceBytes = await readLocation(source);
    const targetExists = await exists(target);
    let unchanged = false;
    if (targetExists) {
      const targetBytes = await readFile(target);
      unchanged = Buffer.compare(Buffer.from(sourceBytes), targetBytes) === 0;
      if (!unchanged && !options.overwrite) {
        throw new Error(`Refusing to overwrite ${target}. Re-run with overwrite enabled.`);
      }
    }

    const status: InstalledRegistryFile["status"] = options.dryRun
      ? "planned"
      : unchanged
        ? "unchanged"
        : targetExists
          ? "updated"
          : "installed";
    if (!options.dryRun && !unchanged) writes.push({ target, bytes: sourceBytes });
    results.push({ item: item.name, source, target, status });
  }
  return { files: results, writes };
}

/**
 * Installs a registry item and its registryDependencies in dependency-first
 * order. Source files are copied into the consumer's repository; there is no
 * opaque runtime component package.
 */
export async function installFromRegistry(
  registryLocation: string,
  itemName: string,
  options: InstallRegistryOptions,
): Promise<InstallRegistryResult> {
  const registry = await loadRegistryIndex(registryLocation);
  const registryBase = baseOf(registryLocation);
  const visited = new Set<string>();
  const visiting = new Set<string>();
  const installedItems: string[] = [];
  const files: InstalledRegistryFile[] = [];
  const dependencies = new Set<string>();
  const devDependencies = new Set<string>();
  const writes: Array<{ target: string; bytes: Uint8Array }> = [];

  async function visit(name: string): Promise<void> {
    if (visited.has(name)) return;
    if (visiting.has(name)) throw new Error(`Registry dependency cycle detected at ${name}.`);
    const entry = registry.items.find((candidate) => candidate.name === name);
    if (!entry) throw new Error(`Registry item not found: ${name}`);
    visiting.add(name);
    const location = resolveLocation(registryBase, entry.path);
    const item = await loadRegistryItem(location);
    if (item.name !== name) throw new Error(`Registry entry ${name} points to item ${item.name}.`);
    for (const dependency of item.registryDependencies ?? []) await visit(dependency);
    const installed = await installItem(item, location, options);
    files.push(...installed.files);
    writes.push(...installed.writes);
    for (const dependency of item.dependencies ?? []) dependencies.add(dependency);
    for (const dependency of item.devDependencies ?? []) devDependencies.add(dependency);
    visiting.delete(name);
    visited.add(name);
    installedItems.push(name);
  }

  await visit(itemName);
  if (!options.dryRun) {
    const planned = new Map<string, Uint8Array>();
    for (const write of writes) {
      const previous = planned.get(write.target);
      if (previous !== undefined && Buffer.compare(Buffer.from(previous), Buffer.from(write.bytes)) !== 0) {
        throw new Error(`Registry items plan conflicting writes for ${write.target}.`);
      }
      planned.set(write.target, write.bytes);
    }
    for (const [target, bytes] of planned) {
      await mkdir(dirname(target), { recursive: true });
      await writeFile(target, bytes);
    }
  }
  return {
    items: installedItems,
    files,
    dependencies: [...dependencies].sort(),
    devDependencies: [...devDependencies].sort(),
  };
}

/** Validates the complete registry graph, item files, dependency references and source paths. */
export async function validateRegistryTree(location: string): Promise<RegistryValidationResult> {
  const registry = await loadRegistryIndex(location);
  const registryBase = baseOf(location);
  const items = new Map<string, { item: RegistryItem; location: string }>();
  let fileCount = 0;

  for (const entry of registry.items) {
    const itemLocation = resolveLocation(registryBase, entry.path);
    const item = await loadRegistryItem(itemLocation);
    if (item.name !== entry.name) throw new Error(`Registry entry ${entry.name} points to item ${item.name}.`);
    if (items.has(item.name)) throw new Error(`Duplicate registry item: ${item.name}`);
    const itemBase = baseOf(itemLocation);
    for (const file of item.files) {
      await readLocation(resolveLocation(itemBase, file.path));
      fileCount += 1;
    }
    items.set(item.name, { item, location: itemLocation });
  }

  for (const { item } of items.values()) {
    for (const dependency of item.registryDependencies ?? []) {
      if (!items.has(dependency))
        throw new Error(`Registry item ${item.name} references missing dependency ${dependency}.`);
    }
  }

  const visited = new Set<string>();
  const visiting = new Set<string>();
  function visit(name: string): void {
    if (visited.has(name)) return;
    if (visiting.has(name)) throw new Error(`Registry dependency cycle detected at ${name}.`);
    visiting.add(name);
    const record = items.get(name);
    if (!record) throw new Error(`Registry item not found: ${name}`);
    for (const dependency of record.item.registryDependencies ?? []) visit(dependency);
    visiting.delete(name);
    visited.add(name);
  }
  for (const name of items.keys()) visit(name);

  return {
    name: registry.name,
    itemCount: items.size,
    fileCount,
    items: [...items.keys()],
  };
}
