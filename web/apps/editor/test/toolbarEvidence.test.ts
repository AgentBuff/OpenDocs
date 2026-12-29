import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";

const generator = fileURLToPath(new URL("../../../scripts/toolbar-evidence.mjs", import.meta.url));
const entry = { editor: "白板", area: "描边", position: 1, label: "实线", disabled: false };
const shapes = JSON.parse(readFileSync(new URL("../../../../shared/document-shapes.json", import.meta.url), "utf8"));
const samples: {name:string}[] = [...shapes.shapeGroups.flatMap((g:{items:unknown[]})=>g.items), ...shapes.familiarShapes];
const galleries=["插入形状","快捷插入 · 形状"].flatMap(area=>samples.map(({name},i)=>({
  editor:"文档",area,position:i+1,label:name,disabled:false
})));
const art: {name:string; id:string}[] = JSON.parse(readFileSync(new URL("../../../../shared/document-word-art.json", import.meta.url), "utf8"));
const artMenus = ["插入文本框","快捷插入 · 文本框","文本框格式"].flatMap(source => art.map(({name}, i) => ({
  editor:"文档",area:source+" · 艺术字形状",position:i+1,label:name,disabled:false
})));
const annotation = { type: "toolbar-check", description: JSON.stringify(["白板", "描边", "实线"]) };
const success = { status: "passed", annotations: [annotation] };
const failed = { ...success, status: "failed" };

function generate(controls: typeof entry[], attempts = [success], specs: unknown[] = [], html = false) {
  const work = mkdtempSync(join(tmpdir(), "agentbuff-toolbar-"));
  const input = join(work, "report.json"), output = join(work, "controls.csv");
  const test = { projectName: "chromium", expectedStatus: "passed" };
  const attachment = { name: "toolbar-controls.json", body: Buffer.from(JSON.stringify(controls)).toString("base64") };
  const report = { suites: [{ specs: [
    ...specs,
    { tests: [{ ...test, results: [{ status: "passed", attachments: [attachment] }] }] },
    { file: "whiteboard/placement.spec.ts", line: 10, tests: [{ ...test, results: attempts }] },
  ] }] };
  try {
    writeFileSync(input, JSON.stringify(report));
    const reportPath = join(work, "report.html");
    execFileSync(process.execPath, [generator, input, output, ...(html ? [reportPath] : [])], { stdio: "pipe" });
    return readFileSync(html ? reportPath : output, "utf8");
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
}

describe("toolbar evidence CSV", () => {
  it("distinguishes identical labels in separate menus and escapes spreadsheet input", () => {
    const csv = generate([entry, { ...entry, area: "连线" }, { ...entry, position: 2, label: '=a,"b"', disabled: true }]);
    expect(csv.match(/已逐项操作并断言/g)).toHaveLength(1);
    expect(csv).toContain("whiteboard/placement.spec.ts#L10");
    expect(csv).toContain('"连线","1","实线","否","本报告未逐项标注"');
    expect(csv).toContain(`"'=a,""b""","是"`);
  });
  it("embeds controls as inert JSON and includes the task comparison in the offline report", () => {
    const label = "</script><script>alert(1)</script>";
    const html = generate([entry, { ...entry, label, position: 2 }, ...galleries, ...artMenus], [success], [], true);
    expect(html).not.toContain(label);
    expect(html).toContain("\\u003c/script>");
    expect(html).toContain("whiteboard/placement.spec.ts#L10");
    expect(html).toContain("表格保护的跨账号验证");
    const embedded = html.match(/^const \{controls,[^}]+\}=(\{.*\});$/m);
    expect(embedded).not.toBeNull();
    const report = JSON.parse(embedded![1]!);
    expect(report.wordArt).toEqual(art);
    expect(report.adjustmentSample.text).toMatch(/^  中文A1/);
    expect(report.adjustmentSample.steps).toEqual([]);
    expect(report.plugins).toHaveLength(16);
    expect(report.ribbon).toHaveLength(145);
    expect(report.ribbon.map((row:string[])=>row[0])).toEqual(Array.from({length:145},(_,i)=>String(i+1)));
    expect(report.fontSizes).toHaveLength(33);
    expect(report.fontSizes).toContainEqual(["15","10.5","10.5","10.5","五号"]);
    const media = report.sections.find((s: { title: string }) => s.title === "表格图片与本地附件");
    expect(media.sources.map((s: { label: string }) => s.label)).toContain("单元格图片示例");
    expect(media.sources.every((s: { href: string }) => s.href.startsWith("https://"))).toBe(true);
    expect(html).not.toContain("/* REPORT_DATA */");
  });
  it("rejects a missing or mislabeled shape before generating the report", () => {
    expect(() => generate([entry, ...galleries.slice(1)], [success], [], true)).toThrow("插入形状图样与实测顺序不一致");
    const changed=galleries.map((row,i)=>i===samples.length ? {...row,label:"错误图样"}:row);
    expect(() => generate([entry,...changed], [success], [], true)).toThrow("快捷插入 · 形状图样与实测顺序不一致");
  });
  it("rejects an incomplete set of WordArt previews in any one of the three menus", () => {
    for(const area of new Set(artMenus.map(row=>row.area))){
      const rest=artMenus.filter(row=>row.area!==area || row.position!==34);
      expect(()=>generate([entry,...galleries,...rest], [success],[],true)).toThrow(area.replace(" · 艺术字形状","")+"艺术字顺序与清单不一致");
    }
  });
  it("uses the final result and never counts assertions in a failed run", () => {
    expect(generate([entry], [failed])).not.toContain("已逐项操作并断言");
    expect(generate([entry], [failed, success])).toContain("已逐项操作并断言");
  });
  it("only links named function steps from the catalog suite and the matching category", () => {
    const step = { title: "SUM" };
    const spec = {
      title: "formula menu 求和与常用 inserts, calculates and reopens every function",
      file: "spreadsheet/formula-catalog.spec.ts", line: 88,
      tests: [{ projectName: "chromium", expectedStatus: "passed", results: [{ status: "passed", steps: [step] }] }],
    };
    const formula = { ...entry, editor: "表格", area: "公式 · 求和与常用", label: "SUM" };
    expect(generate([entry, formula], [success], [spec])).toContain("formula-catalog.spec.ts#L88");
    expect(generate([entry, formula], [success], [{ ...spec, file: "other.spec.ts" }])).not.toContain("other.spec.ts");
    expect(() => generate([entry, { ...formula, area: "其他" }], [success], [spec])).toThrow("未出现在清单中");
  });
  it("does not credit a previous label after a rename", () => {
    expect(() => generate([{ ...entry, label: "虚线" }])).toThrow("未出现在清单中");
  });
  it("reports duplicate positions and ambiguous labels separately", () => {
    expect(() => generate([entry, entry])).toThrow("清单位置重复");
    expect(() => generate([entry, { ...entry, position: 2 }])).toThrow("同名控件无法唯一匹配");
  });
});
