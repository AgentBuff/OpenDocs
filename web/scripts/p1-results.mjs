// Compare a Playwright --list JSON plan with one run or disjoint shards.
// A passing rerun must never erase the first failure or fill in a skipped case.
import { readFileSync } from "node:fs";
import { pathToFileURL } from "node:url";

function collect(report) {
  const cases = new Map();
  if (report.errors?.length) throw new Error("Playwright 运行错误，请检查原报告");
  function visit(suite) {
    for (const child of suite.suites ?? []) visit(child);
    for (const spec of suite.specs ?? []) {
      const name = spec.file + ":" + spec.line + " " + spec.title;
      if (!spec.id || spec.tests?.length !== 1 || spec.tests[0].projectName !== "chromium")
        throw new Error("需要单个 Chromium 项目记录 " + name);
      if (cases.has(spec.id)) throw new Error("报告中用例重复 " + name);
      cases.set(spec.id, { name, file: spec.file, test: spec.tests[0] });
    }
  }
  visit(report);
  if (!cases.size) throw new Error("未收集到用例");
  return cases;
}

export function checkResults(plan, reports) {
  const expected = collect(plan);
  const seen = new Set();
  const files = new Map();
  const errors = [];
  for (const report of reports) {
    for (const [id, { name, file, test }] of collect(report)) {
      const entry = expected.get(id);
      if (!entry || entry.name !== name) errors.push("与计划不符 " + name);
      if (seen.has(id)) errors.push("重复执行 " + name);
      seen.add(id);
      const first = test.results?.[0];
      if (test.expectedStatus !== "passed" || test.status !== "expected" ||
          test.results?.length !== 1 || first?.status !== "passed" || first.retry !== 0) {
        errors.push("未在首次执行通过 " + name);
      }
      files.set(file, (files.get(file) ?? 0) + 1);
    }
  }
  for (const [id, { name }] of expected) if (!seen.has(id)) errors.push("未执行 " + name);
  if (errors.length) throw new Error(errors.join("\n"));
  return { passed: seen.size, files: Object.fromEntries([...files].sort()) };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const paths = process.argv.slice(2);
  if (paths.length < 2) throw new Error("用法 node scripts/p1-results.mjs plan.json run.json [shard.json ...]");
  const [plan, ...reports] = paths.map(path => JSON.parse(readFileSync(path, "utf8")));
  console.log(JSON.stringify(checkResults(plan, reports), null, 2));
}
