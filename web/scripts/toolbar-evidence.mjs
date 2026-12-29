// Use Playwright's final attempt only. Opening a menu is not evidence for the
// actions inside it. The behavior test must explicitly name each checked item.
import { readFile, writeFile } from "node:fs/promises";
import { Script } from "node:vm";

const [, , input, output, html] = process.argv;
if (!input || !output || input === output || (html && [input, output].includes(html))) throw new Error("用法：node scripts/toolbar-evidence.mjs report.json controls.csv [report.html]");
const report = JSON.parse(await readFile(input, "utf8"));
const checks = new Map();
const guards = new Map();
const samples = new Map();
const styleChecks = new Map();
const unpaired = new Set();
let inventory;
function visit(suite) {
  for (const child of suite.suites ?? []) visit(child);
  for (const spec of suite.specs ?? []) {
    for (const test of spec.tests) {
      const run = test.results.at(-1);
      if (test.projectName !== "chromium" || test.expectedStatus !== "passed" || run?.status !== "passed") continue;
      if (spec.file === "document/style-samples.spec.ts") styleChecks.set(spec.title, spec.file + "#L" + spec.line);
      for (const attachment of run.attachments ?? []) {
        if (attachment.name !== "toolbar-controls.json") continue;
        if (inventory) throw new Error("报告包含多份工具栏清单");
        inventory = JSON.parse(Buffer.from(attachment.body, "base64").toString("utf8"));
      }
      const checked = (key, registry = checks) => {
        if (!registry.has(key)) registry.set(key, new Set());
        registry.get(key).add(`${spec.file}#L${spec.line}`);
      };
      for (const entry of run.annotations ?? []) {
        if (entry.type === "toolbar-check") {
          // The review test names the File trigger. The inventory names the open menu.
          const key = spec.file === "spreadsheet/reviews.spec.ts" &&
            entry.description === JSON.stringify(["表格", "文件", "导出 Excel（含批注）"])
            ? JSON.stringify(["表格", "文件菜单", "导出 Excel（含批注）"])
            : entry.description;
          checked(key);
        }
        if (entry.type === "toolbar-tencent-sample" || entry.type === "toolbar-tencent-menu") {
          const prefix = entry.type === "toolbar-tencent-menu" ? "菜单核对" : "同样本";
          const [editor, area, label, note] = JSON.parse(entry.description);
          const key = JSON.stringify([editor, area, label]);
          if (!note?.startsWith(prefix + " · ") || !run.annotations.some(a => a.type === "toolbar-check" && a.description === key))
            throw new Error(prefix + "记录缺少观察结果或同一用例内的操作断言 " + key);
          if (samples.has(key)) throw new Error(prefix + "记录重复 " + key);
          samples.set(key, note);
        }
        if (entry.type === "toolbar-guard") {
          checked(entry.description, guards);
          if (!run.annotations.some(item => item.type === "toolbar-check" && item.description === entry.description)) {
            unpaired.add(entry.description);
          }
        }
      }
      // formula-catalog has a named test.step per clicked function. The test
      // also verifies every step against the snapshot, TSV and reloaded cell.
      if (spec.file === "spreadsheet/formula-catalog.spec.ts") {
        const category = /^formula menu (.+) inserts, calculates and reopens every function$/.exec(spec.title)?.[1];
        if (!category || !run.steps?.length) throw new Error("函数用例缺少分类或逐函数步骤，请核对报告");
        for (const step of run.steps) checked(JSON.stringify(["表格", "公式 · " + category, step.title]));
      }
    }
  }
}
visit(report);
if (!inventory?.length) throw new Error("报告缺少已通过的工具栏清单测试");
const rows = [["编辑器", "区域", "序号或出现条件", "控件", "采集时禁用", "AgentBuff Office 操作验证", "用例（相对 apps/editor/e2e）", "腾讯端同条件验证"]];
const locations = new Set();
const matched = new Set();
for (const { editor, area, position, label, disabled } of inventory) {
  const location = JSON.stringify([editor, area, position]);
  if (locations.has(location)) throw new Error("清单位置重复 " + location);
  locations.add(location);
  const key = JSON.stringify([editor, area, label]);
  const positive = checks.get(key);
  const blocked = guards.get(key);
  // A control can be enabled in the baseline and disabled during collaboration.
  // Only accept this when the same passing test exercised both states.
  if (blocked && !disabled && unpaired.has(key)) {
    throw new Error("禁用拦截标注与清单不符，采集时可用的控件需要在同一用例内验证两种状态 " + key);
  }
  const sources = blocked && positive ? new Set([...positive, ...blocked]) : positive ?? blocked;
  const status = blocked ? (positive ? "已验证操作和禁用拦截" : "仅验证禁用拦截")
    : positive ? "已逐项操作并断言" : "本报告未逐项标注";
  if (sources && matched.has(key)) throw new Error("同名控件无法唯一匹配 " + key);
  if (sources) matched.add(key);
  rows.push([editor, area, position, label, disabled ? "是" : "否", status,
    sources ? [...sources].join("、") : "", samples.get(key) ?? "待核对"]);
}
// The empty-document inventory cannot see these states. Require the specific
// passing interaction test, never invent an initial position or disabled state.
const contextual = [
  ["document/body-mention.spec.ts", "文档", "审阅 · 批注与建议", "选中提及成员", ["插入正文提及并评论"]],
  ["document/outline-lists.spec.ts", "文档", "开始 · 数字编号库", "选中后续列表", ["继续前一列表", "重新开始编号"]],
  ["toolbar-workspace-smart.spec.ts", "表格", "智能表 · 工具栏", "有已删除记录", ["记录回收站", "关闭回收站"]],
  ["toolbar-workspace-smart.spec.ts", "表格", "智能表 · 记录回收站", "打开回收站", ["查看并恢复", "确认恢复"]],
  ["toolbar-workspace-smart.spec.ts", "表格", "智能表 · 视图设置", "多条件视图", [
    "添加子分组", "添加次要排序", "分组列 2", "排序列 2", "顺序 2", "筛选列 2", "筛选值 2",
    "移除筛选 2", "移除排序 2", "移除分组 2",
  ]],
];
const initialMatches = matched.size;
for (const [file, editor, area, state, labels] of contextual) {
  for (const label of labels) {
    const key = JSON.stringify([editor, area, label]);
    const sources = checks.get(key);
    if (!sources || matched.has(key)) continue;
    if (guards.has(key) || ![...sources].every(source => source.startsWith(file + "#L"))) {
      throw new Error("条件控件的操作来源或禁用状态不符 " + key);
    }
    matched.add(key);
    rows.push([editor, area, state, label, "未采集", "已逐项操作并断言", [...sources].join("、"), samples.get(key) ?? "待核对"]);
  }
}
for (const key of [...checks.keys(), ...guards.keys()]) if (!matched.has(key)) throw new Error("已验证的选项未出现在清单中 " + key);
const quote = value => {
  const text = String(value);
  return '"' + (/^\s*[=+@-]/.test(text) ? "'" : "") + text.replaceAll('"', '""') + '"';
};
await writeFile(output, "\uFEFF" + rows.map(row => row.map(quote).join(",")).join("\r\n") + "\r\n");
console.log(`${locations.size} 条清单记录，${initialMatches} 条关联通过的操作或拦截断言，其中 ${guards.size} 条含禁用拦截。另有 ${matched.size - initialMatches} 条条件控件通过操作验证`);

if (html) {
  // Keep the task comparison and observed controls separate. A matching name
  // does not establish that a task passed on either product.
  const comparison = await readFile(new URL("../quality/tencent-docs-comparison.md", import.meta.url), "utf8");
  const sections = [];
  let title, section, sources = [];
  for (const line of comparison.split("\n")) {
    if (/^#{2,3} /.test(line)) {
      title = line.replace(/^#+ /, "");
      sources = [];
    }
    // Retain the public basis of each topic without leaking local file paths.
    for (const [, label, href] of line.matchAll(/\[([^\]]+)\]\((https:\/\/[^)\s]+)\)/g)) {
      const url = new URL(href);
      if (url.protocol !== "https:" || url.username || url.password || sources.some(s => s.href === url.href)) continue;
      sources.push({ label, href: url.href });
    }
    if (!line.startsWith("| ") || title === "本轮覆盖范围") { section = undefined; continue; }
    if (line.startsWith("| ---")) continue;
    const cells = line.slice(1, -1).split(" | ").map(value => value.trim()
      .replace(/\[([^\]]+)\]\([^)]+\)/g, "$1").replace(/\*\*|`/g, ""));
    if (!section) {
      section = { title, headers: cells, rows: [], sources };
      sections.push(section);
    } else {
      if (cells.length !== section.headers.length) throw new Error("对照表列数不一致 " + title);
      section.rows.push(cells);
    }
  }
  const desktop = (await readFile(new URL("../quality/tencent-document-desktop.md", import.meta.url), "utf8"))
    .split("\n");
  // Several tables have numbered rows. Keep each lookup within its heading
  // so that a new menu cannot be counted as part of the desktop ribbon.
  function desktopTable(title, count, width) {
    const first = desktop.indexOf("## " + title);
    if (first < 0) throw new Error("对照表不存在 " + title);
    const lines = [];
    for (const line of desktop.slice(first + 1)) {
      if (line.startsWith("## ")) break;
      if (line.startsWith("| ")) lines.push(line.slice(2, -2).split(" | "));
    }
    if (lines.length !== count + 2 || lines.some(row => row.length !== width))
      throw new Error("对照表不完整 " + title);
    return lines.slice(2);
  }
  const adjustmentHeading = "全文调整实测";
  const sampleHeading = "查找替换和字数统计";
  const painterHeading = "格式刷与清除格式实测";
  const characterHeading = "字符格式与快捷键实测";
  const quickStyleSample = {
    text: desktop.slice(desktop.indexOf("## 快速样式") + 1, desktop.indexOf("## 主按钮"))
      .filter(line => line.startsWith(">")).map(line => line.slice(2)).join("\n"),
    sequences: desktopTable("字符样式与段落样式切换", 8, 4).flatMap(([action, observed, local, prefix]) => {
      const proof = Array.from(styleChecks).find(([title]) => title.startsWith(prefix));
      return proof ? [[action, observed, local + " · " + proof[1]]] : [];
    }),
    steps: desktopTable("快速样式", 22, 7)
      .filter(([label]) => samples.has(JSON.stringify(["文档", "开始 · 更多段落样式", label])))
      .map(([label,,,,local,outline,observed]) => [label + " · " + (outline === "不入目录" ? "正文级" : "大纲 " + outline + " 级"), observed, local]),
  };
  if (quickStyleSample.text !== "项目概览\n本期工作\n交付清单") throw new Error("缺少快速样式样本");
  const galleryHeading = "项目符号和数字编号";
  const gallerySample = {
    text: desktop.slice(desktop.indexOf("## " + galleryHeading) + 1, desktop.indexOf("## 形状"))
      .filter(line => line.startsWith(">")).map(line => line.slice(2)).join("\n"),
    steps: desktopTable(galleryHeading, 30, 6).filter(([group,,,label,observed,expected]) => {
      const area = group === "项目符号" ? "开始 · 项目符号库" : "开始 · 数字编号库";
      const row = rows.find(r => r[0] === "文档" && r[1] === area && r[3] === label);
      if (!row?.[7].startsWith("同样本 · ")) return false;
      if (!row[7].endsWith("本地全文 " + expected + "，腾讯全文 " + observed))
        throw new Error("列表样式实测不符 " + label);
      return true;
    }),
  };
  if (gallerySample.text !== "项目概览\n本期工作\n交付清单\n下期计划") throw new Error("缺少列表样式样本");
  const paragraphHeading = "段落对齐、缩进与行距实测";
  const listHeading = "列表与待办实测";
  const listSample = {
    steps: desktopTable(listHeading, 3, 3).filter(([label]) => rows.some(row =>
      row[0] === "文档" && row[1] === "开始" && row[3] === label && row[7].startsWith("同样本 · "))),
    text: desktop.slice(desktop.indexOf("## " + listHeading) + 1, desktop.indexOf("## " + paragraphHeading))
      .filter(line => line.startsWith(">")).map(line => line.slice(2)).join("\n"),
  };
  if (listSample.text !== "甲段开头\n乙段中间\n丙段末尾") throw new Error("缺少列表与待办样本");
  const paragraphSample = {
    steps: desktopTable(paragraphHeading, 8, 3).filter(([label]) => rows.some(row =>
      row[0] === "文档" && row[1] === "开始" && row[3] === label && row[7].startsWith("同样本 · "))),
    text: desktop.slice(desktop.indexOf("## " + paragraphHeading) + 1, desktop.indexOf("## " + characterHeading))
      .filter(line => line.startsWith(">")).map(line => line.slice(2)).join("\n"),
  };
  if (paragraphSample.text !== "甲段开头\n乙段中间\n丙段末尾") throw new Error("缺少段落格式样本");
  const characterSample = {
    steps: desktopTable(characterHeading, 9, 3).filter(([label]) => rows.some(row =>
      row[0] === "文档" && row[7].startsWith("同样本 · ") &&
      (label === "划词快捷工具栏" ? row[1] === label : row[1] === "开始" && row[3] === label))),
    text: desktop.slice(desktop.indexOf("## " + characterHeading) + 1, desktop.indexOf("## " + painterHeading))
      .filter(line => line.startsWith(">")).map(line => line.slice(2)).join("\n"),
  };
  if (characterSample.text !== "甲乙丙丁戊己庚辛") throw new Error("缺少字符格式样本");
  const painterSample = {
    steps: desktopTable(painterHeading, 6, 3).filter(([label]) => rows.some(row =>
      row[0] === "文档" && row[1] === "开始" && row[3] === label && row[7].startsWith("同样本 · "))),
    text: desktop.slice(desktop.indexOf("## " + painterHeading) + 1, desktop.indexOf("## " + adjustmentHeading))
      .filter(line => line.startsWith(">")).map(line => line.slice(2)).join("\n"),
  };
  if (!painterSample.text.includes("乙段中间")) throw new Error("缺少格式刷的跨段样本");
  const adjustmentSample = {
    steps: desktopTable(adjustmentHeading, 30, 3),
    text: desktop.slice(desktop.indexOf("## " + adjustmentHeading) + 1, desktop.indexOf("## " + sampleHeading))
      .filter(line => line.startsWith("> ")).map(line => line.slice(2)).join("\n"),
  };
  if (!adjustmentSample.text?.startsWith("  中文A1")) throw new Error("缺少混排样本或段首空格");
  // A partial report may omit an entire toolbar. Only show rows with a passing paired assertion.
  adjustmentSample.steps = adjustmentSample.steps.filter(([action]) => {
    const [tab, label] = action.split(" → ");
    return rows.some(row => row[0] === "文档" && (row[1] === tab + " · 全文调整" || row[1].startsWith(tab + " · 全文调整 · ")) &&
      row[3] === label && row[7].startsWith("同样本 · "));
  });
  const findSample = {
    steps: desktopTable(sampleHeading, 6, 3),
    text: desktop.slice(desktop.indexOf("## " + sampleHeading) + 1, desktop.indexOf("## 字体颜色、底纹与文字高亮"))
      .filter(line => line.startsWith("> ")).map(line => line.slice(2)).join("\n"),
  };
  if (!findSample.text) throw new Error("未找到查找和统计的实测原文");
  const quickInsert = desktopTable("快捷插入",29,4);
  const plugins = desktopTable("插件",16,4);
  const fontSizes = desktopTable("字号与字体设置",33,5);
  const ribbon = desktopTable("主按钮",145,9);
  if (ribbon.some((row,i)=>row[0]!==String(i+1))) throw new Error("腾讯桌面文档入口顺序有误");
  const template = await readFile(new URL("./toolbar-report.html", import.meta.url), "utf8");
  const catalog = JSON.parse(await readFile(new URL("../../shared/document-shapes.json", import.meta.url), "utf8"));
  const shapeGroups = [...catalog.shapeGroups, { title: "常用组合", items: catalog.familiarShapes }];
  const expectedShapes = shapeGroups.flatMap(group => group.items.map(item => item.name));
  for (const area of ["插入形状", "快捷插入 · 形状"]) {
    const names = inventory.filter(row=>row.editor==="文档" && row.area===area).map(row=>row.label);
    if (JSON.stringify(names) !== JSON.stringify(expectedShapes)) throw new Error(area + "图样与实测顺序不一致");
  }
  const wordArt = JSON.parse(await readFile(new URL("../../shared/document-word-art.json",import.meta.url),"utf8"));
  for(const source of ["插入文本框","快捷插入 · 文本框","文本框格式"]){
    const actual=inventory.filter(r=>r.editor==="文档"&&r.area===source+" · 艺术字形状").map(r=>r.label);
    if(JSON.stringify(actual)!==JSON.stringify(wordArt.map(p=>p.name)))throw new Error(source+"艺术字顺序与清单不一致");
  }
  const taskRows = sections.flatMap(s => s.rows);
  const gapText = await readFile(new URL("../quality/tencent-gaps.md", import.meta.url), "utf8");
  const gaps = gapText.split("\n").filter(line => line.startsWith("| P")).map(line => {
    const cells = line.slice(2, -2).split(" | ");
    const [priority, state, , reference] = cells;
    const [id, ...name] = reference.split(" · ");
    if (cells.length !== 6 || !["P1", "P2"].includes(priority) || !["缺失", "部分", "差异", "待验"].includes(state)
      || !name.length || !taskRows[Number(id) - 1]?.[0].startsWith(name.join(" · "))) {
      throw new Error("重点差异与任务表不匹配 " + line);
    }
    cells[3] = id;
    return cells;
  });
  const data = JSON.stringify({ gaps, wordArt, findSample, adjustmentSample, painterSample, characterSample, paragraphSample, listSample, gallerySample, quickStyleSample, controls: rows.slice(1), headers: rows[0], sections, ribbon, plugins, quickInsert, fontSizes, shapeGroups }).replaceAll("<", "\\u003c");
  const page = template.replace("/* REPORT_DATA */", () => data);
  const script = page.match(/<script>([\s\S]*?)<\/script>/)?.[1];
  if (!script || !template.includes("/* REPORT_DATA */")) throw new Error("报告模板缺少脚本或数据位置");
  // Compile without executing the browser code before publishing the offline report.
  new Script(script, { filename: "toolbar-report.html" });
  await writeFile(html, page);
}
