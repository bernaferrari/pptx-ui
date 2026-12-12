#!/usr/bin/env node
// Generate docs/TAILWIND_REFERENCE.md from the Tailwind compiler itself.
//
//   node scripts/tailwind-reference.ts          # rewrite the reference
//   node scripts/tailwind-reference.ts --check  # fail when it is stale
//
// Every candidate utility built from the default preset's scales is compiled
// against each primitive type. Only candidates that compile without a
// diagnostic are listed, so the reference cannot claim support the compiler
// does not have.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { inspectClassName, pointBasedPreset, tailwindCapabilities } from "@pptx-ui/core/tailwind";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const output = join(root, "docs", "TAILWIND_REFERENCE.md");
const theme = pointBasedPreset.theme!;
const keys = (scale: object | undefined) => Object.keys(scale ?? {});
const TARGETS = ["box", "text", "image", "shape", "line", "slide"] as const;

interface Group {
  readonly family: string;
  readonly pattern: string;
  readonly candidates: readonly string[];
}

const spacing = keys(theme.spacing);
const sizing = [...keys(theme.sizing), ...spacing];
const colors = keys(theme.colors);
const alphaColors = colors.flatMap((color) => keys(theme.opacity).map((alpha) => `${color}/${alpha}`));
const scaleOf = (prefix: string, scale: readonly string[]) =>
  scale.map((key) => (key === "DEFAULT" ? prefix : `${prefix}-${key}`));
const each = (prefixes: readonly string[], scale: readonly string[]): Group[] =>
  prefixes.map((prefix) => ({ family: "", pattern: `${prefix}-{key}`, candidates: scaleOf(prefix, scale) }));
const family = (name: string, groups: readonly Group[]): Group[] => groups.map((group) => ({ ...group, family: name }));
const words = (pattern: string, list: readonly string[]): Group => ({ family: "", pattern, candidates: list });

const groups: Group[] = [
  ...family("Flex layout", [
    words("direction", ["flex-row", "flex-col"]),
    words("flex", ["flex-1", "flex-auto", "flex-initial", "flex-none"]),
    words("grow and shrink", ["grow", "grow-0", "shrink", "shrink-0"]),
    ...each(["basis"], sizing),
  ]),
  ...family("Alignment", [
    words("items", ["items-start", "items-center", "items-end", "items-stretch"]),
    words("justify", [
      "justify-start",
      "justify-center",
      "justify-end",
      "justify-between",
      "justify-around",
      "justify-evenly",
    ]),
    words("self", ["self-auto", "self-start", "self-center", "self-end", "self-stretch"]),
  ]),
  ...family("Positioning", [
    words("position", ["relative", "absolute"]),
    ...each(["inset", "inset-x", "inset-y", "top", "right", "bottom", "left"], sizing),
  ]),
  ...family(
    "Spacing",
    each(
      ["p", "px", "py", "pt", "pr", "pb", "pl", "m", "mx", "my", "mt", "mr", "mb", "ml", "gap", "gap-x", "gap-y"],
      spacing,
    ),
  ),
  ...family("Sizing", each(["w", "h", "min-w", "min-h", "max-w", "max-h"], sizing)),
  ...family("Color", each(["bg", "text", "border", "fill", "stroke"], [...colors, "transparent"])),
  ...family("Color alpha", each(["bg", "text", "border", "fill", "stroke"], alphaColors)),
  ...family("Typography", [
    ...each(["text"], keys(theme.fontSize)),
    ...each(["font"], [...keys(theme.fontWeight), ...keys(theme.fontFamily)]),
    ...each(["leading"], keys(theme.lineHeight)),
    ...each(["tracking"], keys(theme.letterSpacing)),
    words("alignment", [
      "text-left",
      "text-center",
      "text-right",
      "text-justify",
      "align-top",
      "align-middle",
      "align-bottom",
    ]),
    words("style and case", ["italic", "not-italic", "uppercase", "lowercase", "normal-case"]),
    words("wrapping", ["text-wrap", "text-balance", "whitespace-nowrap", "truncate"]),
  ]),
  ...family("Text policy", [
    ...each(["max-lines", "line-clamp"], ["1", "2", "3", "4", "5", "6"]),
    words("overflow", ["pptx-overflow-shrink", "pptx-overflow-clip", "pptx-overflow-truncate", "pptx-overflow-error"]),
  ]),
  ...family("Surfaces", [
    words("border width", ["border", "border-0", "border-2", "border-4", "border-8"]),
    ...each(["rounded"], keys(theme.borderRadius)),
    ...each(["shadow"], keys(theme.boxShadow)),
    ...each(["opacity"], keys(theme.opacity)),
  ]),
  ...family("Presentation policy", [
    words("canvas", ["allow-overlap", "allow-outside"]),
    ...each(["z"], keys(theme.zIndex)),
    ...each(["rotate"], keys(theme.rotate)),
  ]),
  ...family("Images", [words("fit", ["object-contain", "object-cover", "object-fill"])]),
  ...family("Native paint", [...each(["stroke"], ["0", "1", "2", "4", "8"])]),
  ...family("Aliases", [words("default preset aliases", keys(pointBasedPreset.aliases))]),
];

interface Row {
  readonly pattern: string;
  readonly accepted: string[];
  readonly targets: Set<string>;
  readonly properties: Set<string>;
}

function compileGroup(group: Group): Row {
  const row: Row = { pattern: group.pattern, accepted: [], targets: new Set(), properties: new Set() };
  for (const candidate of group.candidates) {
    let ok = false;
    for (const nodeType of TARGETS) {
      const result = inspectClassName(candidate, {}, { nodeType });
      if (result.diagnostics.length > 0) continue;
      const names = [...Object.keys(result.style), ...Object.keys(result.props).map((name) => `${name} (prop)`)];
      // A clean compile with no output clears what an earlier class set, as
      // `shadow-none` after `shadow-sm` does.
      if (names.length === 0) names.push("clears an earlier value");
      ok = true;
      row.targets.add(nodeType);
      for (const name of names) row.properties.add(name);
    }
    if (ok) row.accepted.push(candidate);
  }
  return row;
}

const NAMED_SCALES: ReadonlyArray<readonly [string, readonly string[]]> = [
  ["[sizing scale](#scales)", sizing],
  ["[spacing scale](#scales)", spacing],
  ["[color tokens](#scales) and `transparent`", [...colors, "transparent"]],
  ["[color tokens](#scales)", colors],
  ["`{color}/{alpha}`: any [color token](#scales) with an `opacity-{key}` value or `[0–1]`", alphaColors],
];

function keyList(row: Row): string {
  const prefix = row.pattern.endsWith("-{key}") ? row.pattern.slice(0, -"{key}".length) : undefined;
  if (prefix) {
    const accepted = row.accepted.map((utility) => utility.slice(prefix.length));
    for (const [name, scale] of NAMED_SCALES) {
      if (accepted.length === scale.length && scale.every((key) => accepted.includes(key))) return name;
    }
  }
  const shown = row.accepted.map((utility) =>
    prefix && utility.startsWith(prefix)
      ? utility.slice(prefix.length)
      : utility === prefix?.slice(0, -1)
        ? `${utility}`
        : utility,
  );
  return shown.map((key) => (key === prefix?.slice(0, -1) ? `\`${key}\` (bare)` : `\`${key}\``)).join(" ");
}

const families = new Map<string, Row[]>();
for (const group of groups) {
  const row = compileGroup(group);
  if (row.accepted.length === 0) continue;
  const rows = families.get(group.family) ?? [];
  rows.push(row);
  families.set(group.family, rows);
}

const lines = [
  "# Tailwind utility reference",
  "",
  "<!-- Generated by `node scripts/tailwind-reference.ts` from the compiler. Do not edit. -->",
  "",
  "Every utility below compiled without a diagnostic against the default point-based",
  "preset. **Applies to** lists the primitives that accept it; typography needs",
  "`<Text>`, `object-*` needs `<Image>`. Project themes and `theme.extend` add keys",
  "to these scales. For the contract and the reasons behind it, see",
  "[TAILWIND.md](TAILWIND.md).",
  "",
  `Canonical unit: ${tailwindCapabilities.canonicalUnit}. Spacing step: ${tailwindCapabilities.defaultSpacingStep} pt, so \`p-4\` is 16 pt.`,
  `Arbitrary values accept ${tailwindCapabilities.arbitraryUnits.map((unit) => `\`${unit}\``).join(", ")}, for example \`w-[240pt]\` or \`text-[#142638]\`.`,
  "## Scales",
  "",
  "| Scale | Keys |",
  "| --- | --- |",
  `| Spacing (key × ${tailwindCapabilities.defaultSpacingStep} pt) | ${spacing.map((key) => `\`${key}\``).join(" ")} |`,
  `| Sizing (fractions, plus the spacing scale) | ${keys(theme.sizing)
    .map((key) => `\`${key}\``)
    .join(" ")} |`,
  `| Color tokens | ${colors.map((key) => `\`${key}\``).join(" ")} |`,
  "",
];
for (const [name, rows] of families) {
  lines.push(`## ${name}`, "", "| Utility | Keys | Applies to | Sets |", "| --- | --- | --- | --- |");
  for (const row of rows) {
    lines.push(
      `| \`${row.pattern}\` | ${keyList(row)} | ${[...row.targets].join(", ")} | ${[...row.properties]
        .sort()
        .map((property) => (property.includes(" ") && !property.endsWith("(prop)") ? property : `\`${property}\``))
        .join(", ")} |`,
    );
  }
  lines.push("");
}
lines.push(
  "## Rejected by design",
  "",
  ...tailwindCapabilities.unsupportedVariantFamilies.map((item) => `- ${item}`),
  ...tailwindCapabilities.unsupportedCssFamilies.map((item) => `- ${item}`),
  "",
);
const report = `${lines.join("\n").trimEnd()}\n`;

if (process.argv.includes("--check")) {
  const current = existsSync(output) ? readFileSync(output, "utf8") : "";
  if (current !== report) {
    console.error("docs/TAILWIND_REFERENCE.md is out of date. Run `pnpm docs:tailwind`.");
    process.exitCode = 1;
  }
} else {
  writeFileSync(output, report);
  console.log(`Wrote ${output}`);
}
