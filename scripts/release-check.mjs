#!/usr/bin/env node
/** Reproducible static gates for a checkout or source release. */
import { execFileSync } from "node:child_process";
import { access, readFile, readdir } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { resolve } from "node:path";

const root = fileURLToPath(new URL("..", import.meta.url));
const read = (file) => readFile(resolve(root, file), "utf8");
for (const file of ["RELEASE.md", "CONTRIBUTING.md", "SECURITY.md", "crates/oo-server/migrations/README.md"]) {
  await access(resolve(root, file));
}
const version = JSON.parse(await read("web/package.json")).version;
const cargo = await read("Cargo.toml");
const rustVersion = cargo.split("[workspace.package]")[1]?.match(/^version = "([^"]+)"/m)?.[1];
if (!version || version !== rustVersion) throw new Error("Cargo and web versions must agree");
const metadata = JSON.parse(execFileSync("cargo", ["metadata", "--locked", "--no-deps", "--format-version", "1"], {
  cwd: root, encoding: "utf8", maxBuffer: 8 * 1024 * 1024,
}));
for (const pkg of metadata.packages) {
  if (pkg.version !== version) throw new Error("Version mismatch in " + pkg.name);
}
for (const dir of ["web/apps", "web/packages"]) {
  for (const entry of await readdir(resolve(root, dir), { withFileTypes: true })) {
    if (!entry.isDirectory()) continue;
    const file = dir + "/" + entry.name + "/package.json";
    if (JSON.parse(await read(file)).version !== version) throw new Error("Version mismatch in " + file);
  }
}
if (JSON.parse(await read("scripts/generated/openapi.json")).info.version !== version) {
  throw new Error("OpenAPI version mismatch");
}
if (!(await read("CHANGELOG.md")).split("\n").includes("## " + version)) {
  throw new Error("Missing changelog section for " + version);
}
console.log("Checking AgentBuff Office " + version);
for (const [command, args] of [
  ["node", ["scripts/check-generated-api-contract.mjs"]],
  ["cargo", ["fmt", "--all", "--", "--check"]],
  ["node", ["scripts/dependency-audit.mjs"]],
]) {
  execFileSync(command, args, {
    cwd: root, stdio: "inherit", env: { ...process.env, OO_REQUIRE_DEPENDENCY_SCANNERS: "1" },
  });
}
console.log("Static checks passed. Complete the tests and manual checks in RELEASE.md before tagging.");
