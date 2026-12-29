import { test } from "node:test";
import assert from "node:assert/strict";
import { checkResults } from "./p1-results.mjs";

function report(...ids) {
  const specs = ids.map(id => ({
    id, title: "edit " + id, line: 5, file: id + ".spec.ts",
    tests: [{ projectName: "chromium", expectedStatus: "passed", status: "expected",
      results: [{ status: "passed", retry: 0 }] }],
  }));
  return { suites: [{ suites: [{ specs }] }] };
}

test("counts disjoint files once even if the order of workers changes", () => {
  assert.deepEqual(checkResults(report("a", "b"), [report("b"), report("a")]),
    { passed: 2, files: { "a.spec.ts": 1, "b.spec.ts": 1 } });
});

test("rejects duplicates, missing cases, replaced tests and suite failures", () => {
  const plan = report("a", "b");
  assert.throws(() => checkResults(plan, [report("a"), report("a")]), /重复执行/);
  assert.throws(() => checkResults(plan, [report("a")]), /未执行/);
  assert.throws(() => checkResults(plan, [report("a", "c")]), /与计划不符/);
  assert.throws(() => checkResults(plan, [{ ...plan, errors: [{}] }]), /运行错误/);
});

test("skips, expected failures, retries and empty plans cannot pass", () => {
  assert.throws(() => checkResults(report(), []), /未收集/);
  for (const changes of [
    { status: "skipped", results: [] },
    { expectedStatus: "failed", results: [{ status: "failed", retry: 0 }] },
    { results: [{ status: "failed", retry: 0 }, { status: "passed", retry: 1 }] },
    { results: [{ status: "passed", retry: 1 }] },
  ]) {
    const run = report("a");
    Object.assign(run.suites[0].suites[0].specs[0].tests[0], changes);
    assert.throws(() => checkResults(report("a"), [run]), /未在首次执行通过/);
  }
});
