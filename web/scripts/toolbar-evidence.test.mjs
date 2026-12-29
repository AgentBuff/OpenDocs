import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const script = fileURLToPath(new URL("./toolbar-evidence.mjs", import.meta.url));
const control = { editor: "幻灯片", area: "开始", label: "文本框", position: 1 };
const description = JSON.stringify([control.editor, control.area, control.label]);
const guard = { type: "toolbar-guard", description };
const check = { type: "toolbar-check", description };

function simulate(disabled, runs, file = "guard.spec.ts", item = control) {
  const dir = mkdtempSync(join(tmpdir(), "toolbar-evidence-"));
  try {
    const attachment = { name: "toolbar-controls.json",
      body: Buffer.from(JSON.stringify([{ ...item, disabled }])).toString("base64") };
    const tests = runs.map(({ annotations, status = "passed" }, i) => ({
      projectName: "chromium", expectedStatus: "passed",
      results: [{ annotations, status, attachments: i ? [] : [attachment] }],
    }));
    const report = { suites: [{ specs: [{ file, line: 1, tests }] }] };
    writeFileSync(join(dir, "input.json"), JSON.stringify(report));
    const result = spawnSync(process.execPath, [script, "input.json", "output.csv"], { cwd: dir, encoding: "utf8" });
    return { status: result.status, result: result.status === 0 ? readFileSync(join(dir, "output.csv"), "utf8") : result.stderr };
  } finally { rmSync(dir, { recursive: true, force: true }); }
}

test("enabled baseline requires a positive action in the same passing test as the guard", () => {
  const both = simulate(false, [{ annotations: [guard, check] }]);
  assert.equal(both.status, 0);
  assert.match(both.result, /"否","已验证操作和禁用拦截"/);
  for (const runs of [[{ annotations: [guard] }], [{ annotations: [guard] }, { annotations: [check] }]]) {
    const unpaired = simulate(false, runs);
    assert.notEqual(unpaired.status, 0);
    assert.match(unpaired.result, /禁用拦截标注与清单不符/);
  }
});

test("disabled baseline still supports guard-only evidence and ignores failed actions", () => {
  const only = simulate(true, [{ annotations: [guard] }, { annotations: [check], status: "failed" }]);
  assert.equal(only.status, 0);
  assert.match(only.result, /"是","仅验证禁用拦截"/);
});

test("menu inspection has a separate label and requires a local action in the same test", () => {
  const menu = { type: "toolbar-tencent-menu",
    description: JSON.stringify([control.editor, control.area, control.label, "菜单核对 · 选项"]) };
  const result = simulate(false, [{ annotations: [check, menu] }]);
  assert.equal(result.status, 0);
  assert.match(result.result, /菜单核对 · 选项/);
  assert.doesNotMatch(result.result, /同样本/);
  assert.notEqual(simulate(false, [{ annotations: [menu] }, { annotations: [check] }]).status, 0);
  assert.notEqual(simulate(false, [{ annotations: [check, { ...menu, type: "toolbar-tencent-sample" }] }]).status, 0);
});

test("context controls require a passing matching scenario and retain unknown initial state", () => {
  const file = "document/body-mention.spec.ts";
  const mention = { ...check, description: JSON.stringify(["文档", "审阅 · 批注与建议", "插入正文提及并评论"]) };
  const runs = [{ annotations: [mention] }];
  const report = simulate(false, runs, file);
  assert.equal(report.status, 0);
  assert.match(report.result, /"选中提及成员","插入正文提及并评论","未采集"/);
  assert.notEqual(simulate(false, runs).status, 0);
  assert.notEqual(simulate(false, [{ annotations: [{ ...mention, type: "toolbar-guard" }] }], file).status, 0);
  assert.doesNotMatch(simulate(false, [{ annotations: [] }, { annotations: [mention], status: "failed" }], file).result, /插入正文提及/);
});

test("spreadsheet review export matches the file menu only if present", () => {
  const file = "spreadsheet/reviews.spec.ts";
  const item = { editor: "表格", area: "文件菜单", label: "导出 Excel（含批注）", position: 5 };
  const runs = [{ annotations: [{ ...check, description: JSON.stringify(["表格", "文件", item.label]) }] }];
  assert.notEqual(simulate(false, runs, file).status, 0);
  const report = simulate(false, runs, file, item);
  assert.equal(report.status, 0);
  assert.match(report.result, /"文件菜单","5","导出 Excel（含批注）","否","已逐项操作并断言"/);
});
