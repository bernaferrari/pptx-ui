export const REGISTRY_SCHEMA_VERSION = 1 as const;

export type RegistryItemType =
  | "registry:component"
  | "registry:theme"
  | "registry:lib"
  | "registry:agent"
  | "registry:example";

export type RegistryFileType =
  | "registry:component"
  | "registry:theme"
  | "registry:lib"
  | "registry:agent"
  | "registry:example";

export interface RegistryFile {
  readonly path: string;
  readonly target: string;
  readonly type: RegistryFileType;
}

export interface RegistryItem {
  readonly $schema?: string;
  readonly schemaVersion: typeof REGISTRY_SCHEMA_VERSION;
  readonly name: string;
  readonly title: string;
  readonly description: string;
  readonly type: RegistryItemType;
  readonly dependencies?: readonly string[];
  readonly devDependencies?: readonly string[];
  readonly registryDependencies?: readonly string[];
  readonly files: readonly RegistryFile[];
  readonly metadata?: Readonly<Record<string, unknown>>;
}

export interface RegistryIndexEntry {
  readonly name: string;
  readonly path: string;
  readonly description?: string;
}

export interface RegistryIndex {
  readonly $schema?: string;
  readonly schemaVersion: typeof REGISTRY_SCHEMA_VERSION;
  readonly name: string;
  readonly homepage?: string;
  readonly items: readonly RegistryIndexEntry[];
}

export interface InstallRegistryOptions {
  readonly projectRoot: string;
  readonly overwrite?: boolean;
  readonly dryRun?: boolean;
  /** Optional local directory bounding relative registry source files. */
  readonly sourceRoot?: string;
}

export interface ValidateRegistryOptions {
  /** Optional local directory bounding relative registry source files. */
  readonly sourceRoot?: string;
}

export interface InstalledRegistryFile {
  readonly item: string;
  readonly source: string;
  readonly target: string;
  readonly status: "installed" | "updated" | "unchanged" | "planned";
}

export interface InstallRegistryResult {
  readonly items: readonly string[];
  readonly files: readonly InstalledRegistryFile[];
  readonly dependencies: readonly string[];
  readonly devDependencies: readonly string[];
}

export interface RegistryValidationResult {
  readonly name: string;
  readonly itemCount: number;
  readonly fileCount: number;
  readonly items: readonly string[];
}
