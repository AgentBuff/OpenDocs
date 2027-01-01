// Explicit maintainer operation. Installs and builds never read another checkout.
import { mkdir, readFile, readdir, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { join, resolve } from "node:path";

const web = fileURLToPath(new URL("../", import.meta.url));
const [mode, source] = process.argv.slice(2);
if (!["--check", "--update"].includes(mode) || !source || process.argv.length !== 4) {
  throw Error("Usage: node scripts/sync-platform.mjs --check|--update <AgentBuff packages directory>");
}
const json = async file => JSON.parse(await readFile(file, "utf8"));
const editor = await json(join(web, "apps/editor/package.json"));
const deps = { ...editor.dependencies, ...editor.devDependencies };
const snapshots = new Map();

for (const id of ["tokens", "shell"]) {
  const dir = "agentbuff-" + id;
  const upstream = resolve(source, dir);
  const dest = join(web, "vendor", dir);
  const pkg = await json(join(upstream, "package.json"));
  if (pkg.name !== "@agentbuff/" + id || pkg.license !== "Apache-2.0") {
    throw Error("Review name and license in " + upstream);
  }
  const files = new Set();
  for (const entry of await readdir(join(upstream, "src"), { withFileTypes: true })) {
    if (/\.(test|spec)\./.test(entry.name)) continue;
    if (!entry.isFile() || !/\.(tsx?|css)$/.test(entry.name)) throw Error("Review new source " + entry.name);
    files.add(entry.name);
    snapshots.set(join(dest, "src", entry.name), await readFile(join(upstream, "src", entry.name)));
  }
  // Fail on removed files instead of silently retaining or deleting local work.
  const prior = await readdir(join(dest, "src")).catch(error => {
    if (error.code === "ENOENT") return [];
    throw error;
  });
  for (const file of prior) if (!files.has(file)) throw Error("Review obsolete file " + join(dest, "src", file));

  // Publish the original public paths as source entry points. The Office
  // compiler consumes TS directly and Vite bundles the CSS once.
  const manifest = {
    name: pkg.name, version: pkg.version, private: true, license: pkg.license,
    type: pkg.type, sideEffects: pkg.sideEffects, exports: {},
  };
  for (const [key, value] of Object.entries(pkg.exports)) {
    const output = typeof value === "string" ? value : value.import;
    let file = output.replace(/^\.\/dist\//, "").replace(/\.js$/, ".ts");
    if (id === "shell" && file === "style.css") file = "shell.css";
    if (!files.has(file)) throw Error("Review missing source for " + output);
    manifest.exports[key] = "./src/" + file;
  }
  for (const dep of Object.keys(pkg.dependencies ?? {})) {
    if (dep !== "@agentbuff/tokens") throw Error("Review new dependency " + dep);
    manifest.dependencies = { [dep]: "workspace:*" };
  }
  if (pkg.peerDependencies) {
    manifest.peerDependencies = pkg.peerDependencies;
    manifest.devDependencies = {};
    for (const dep of [...Object.keys(pkg.peerDependencies), "@types/react", "@types/react-dom"]) {
      if (!deps[dep]) throw Error("Missing editor dependency " + dep);
      manifest.devDependencies[dep] = deps[dep];
    }
  }
  snapshots.set(join(dest, "package.json"), Buffer.from(JSON.stringify(manifest, null, 2) + "\n"));
}

for (const [file, content] of snapshots) {
  if (mode === "--check") {
    if (!content.equals(await readFile(file))) throw Error("Platform snapshot differs in " + file);
  } else {
    await mkdir(resolve(file, ".."), { recursive: true });
    await writeFile(file, content);
  }
}
console.log(mode, snapshots.size, "AgentBuff platform files");
