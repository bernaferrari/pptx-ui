import { spawnSync } from "node:child_process";
import { mkdir, writeFile } from "node:fs/promises";
import { resolve } from "node:path";

interface Exception {
  module: string;
  version: string;
  severity: string;
  boundary: string;
  verification: string;
}
interface Advisory {
  github_advisory_id: string;
  module_name: string;
  severity: string;
  findings?: { version: string }[];
}
const accepted: Readonly<Record<string, Exception>> = Object.freeze({
  "GHSA-w3rx-r6r6-pgpr": {
    module: "image-size",
    version: "1.2.1",
    severity: "high",
    boundary:
      "Only allowlisted image types reach PptxGenJS; ICNS, HEIF, AVIF-container, and JPEG XL signatures are refused in @pptx-ui/render-pptx before image-size.",
    verification: "tests/renderers-and-cli.test.mjs — image preparation refuses vulnerable containers before PptxGenJS",
  },
  "GHSA-5p2g-fcmc-qvqq": {
    module: "image-size",
    version: "1.2.1",
    severity: "high",
    boundary:
      "Only allowlisted image types reach PptxGenJS; ICNS, HEIF, AVIF-container, and JPEG XL signatures are refused in @pptx-ui/render-pptx before image-size.",
    verification: "tests/renderers-and-cli.test.mjs — image preparation refuses vulnerable containers before PptxGenJS",
  },
});

const command = process.platform === "win32" ? "pnpm.cmd" : "pnpm";
const audit = spawnSync(command, ["audit", "--prod", "--json"], { encoding: "utf8", maxBuffer: 16 * 1024 * 1024 });
if (audit.error) throw audit.error;
let report: { error?: unknown; advisories?: Record<string, Advisory>; metadata?: { dependencies: number } };
try {
  report = JSON.parse(audit.stdout);
} catch {
  throw new Error(`pnpm audit did not return JSON: ${audit.stderr.trim() || "unknown error"}`);
}

if (report.error || !report.advisories || !Number.isInteger(report.metadata?.dependencies)) {
  throw new Error("The registry did not return a complete production audit report.");
}
const advisories = Object.values(report.advisories);
const unexpected = [];
const observedAccepted: (Exception & { id: string })[] = [];
for (const advisory of advisories) {
  const id = advisory.github_advisory_id;
  const exception = accepted[id];
  const versions = new Set((advisory.findings ?? []).map((finding) => finding.version));
  if (
    !exception ||
    advisory.module_name !== exception.module ||
    advisory.severity !== exception.severity ||
    versions.size !== 1 ||
    !versions.has(exception.version)
  ) {
    unexpected.push({ id, module: advisory.module_name, severity: advisory.severity, versions: [...versions] });
  } else {
    observedAccepted.push({ id, ...exception });
  }
}

const missing = Object.keys(accepted).filter((id) => !observedAccepted.some((item) => item.id === id));
const evidence = {
  schemaVersion: 1,
  ok: unexpected.length === 0,
  runtime: { node: process.version, platform: process.platform, arch: process.arch },
  dependencyCount: report.metadata?.dependencies,
  acceptedAdvisories: observedAccepted,
  resolvedAcceptedAdvisories: missing,
  unexpectedAdvisories: unexpected,
};
await mkdir(resolve("artifacts"), { recursive: true });
const output = resolve("artifacts/security-audit.json");
await writeFile(output, `${JSON.stringify(evidence, null, 2)}\n`, "utf8");

if (unexpected.length > 0) {
  throw new Error(
    `Production dependency audit found unaccepted advisories: ${unexpected.map((item) => `${item.id}:${item.module}@${item.versions.join("|")}`).join(", ")}.`,
  );
}
console.log(
  `Production dependency audit passed with ${observedAccepted.length} narrowly mitigated transitive advisories and ${missing.length} resolved exceptions.`,
);
console.log(`Evidence: ${output}`);
