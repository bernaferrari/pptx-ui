import { lstat, mkdir, readFile, readdir, rm, stat, symlink } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { execFileSync } from "node:child_process";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const nodeModules = resolve(root, "node_modules");
await mkdir(resolve(nodeModules, "@pptx-ui"), { recursive: true });

async function replaceLink(target: string, linkPath: string) {
  await mkdir(dirname(linkPath), { recursive: true });
  try {
    const stat = await lstat(linkPath);
    if (stat.isSymbolicLink()) await rm(linkPath, { force: true });
    else return false;
  } catch {}
  await symlink(target, linkPath, "dir");
  return true;
}

for (const entry of await readdir(resolve(root, "packages"), { withFileTypes: true })) {
  if (!entry.isDirectory()) continue;
  const packageJsonPath = resolve(root, "packages", entry.name, "package.json");
  let packageName;
  try {
    packageName = JSON.parse(await readFile(packageJsonPath, "utf8")).name;
  } catch {
    continue;
  }
  if (typeof packageName !== "string" || !(packageName === "pptx-ui" || packageName.startsWith("@pptx-ui/"))) continue;
  const linkPath = resolve(nodeModules, ...packageName.split("/"));
  await replaceLink(resolve(root, "packages", entry.name), linkPath);
}

const globalRoot = execFileSync("npm", ["root", "-g"], { encoding: "utf8" }).trim();
for (const dependency of ["typescript", "pptxgenjs", "sharp", "skia-canvas"]) {
  const linkPath = resolve(nodeModules, dependency);
  try {
    // Preserve a working package-manager installation. The bootstrap fallback is
    // only for dependency-light source archives that intentionally rely on
    // globally installed build tools.
    await stat(linkPath);
    continue;
  } catch {}
  const globalDependency = resolve(globalRoot, dependency);
  try {
    await stat(globalDependency);
    await replaceLink(globalDependency, linkPath);
  } catch {}
}

const nodeTypesCandidates = [
  resolve(globalRoot, "pptxgenjs/node_modules/@types/node"),
  resolve(globalRoot, "ts-node/node_modules/@types/node"),
];
const installedNodeTypes = await stat(resolve(nodeModules, "@types/node")).catch(() => undefined);
for (const candidate of installedNodeTypes ? [] : nodeTypesCandidates) {
  try {
    await lstat(candidate);
    await replaceLink(candidate, resolve(nodeModules, "@types/node"));
    break;
  } catch {}
}

console.log("Linked local @pptx-ui packages and available global build dependencies.");
