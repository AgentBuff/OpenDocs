// Run against the HTML generated from a complete Chromium toolbar test run.
import { chromium, expect } from "@playwright/test";
import { pathToFileURL } from "node:url";
import { readFile } from "node:fs/promises";

if (!process.argv[2]) throw new Error("请指定 toolbar-evidence.mjs 生成的 HTML 文件");
const browser = await chromium.launch();
try {
  const page = await browser.newPage({ offline: true, viewport: { width: 1440, height: 960 } });
  const errors = [];
  page.on("pageerror", error => errors.push(error.message));
  await page.goto(pathToFileURL(process.argv[2]).href);
  const rows = page.locator("tbody tr");
  await expect(rows.first()).toBeVisible();
  const total = await rows.count();
  // Every recorded occurrence must also link back to a concrete comparison task.
  await expect(rows.locator("td.verified")).toHaveCount(total);
  await expect(rows.filter({hasNot: page.locator("button.related")})).toHaveCount(0);
  for (const [kind, count] of [["文档", 31], ["表格", 12], ["幻灯片", 13], ["思维导图", 10]]) {
    await page.locator('#sheets button[data-name="' + kind + '"]').click();
    await page.selectOption("#area", "插入");
    await expect(rows).toHaveCount(count);
    await expect(page.locator("td.verified")).toHaveCount(count);
    await page.click("#reset");
  }
  await page.locator('#sheets button[data-name="表格"]').click();
  await expect(rows).toHaveCount(1126);
  await expect(page.locator("td.verified")).toHaveCount(1126);
  await expect(page.locator("#counts")).toHaveText("1,110 条已验证操作，16 条仅验证禁用，0 条待补证");
  for (const [level, count, label] of [["guard", 16, "仅验证禁用拦截"], ["both", 35, "已验证操作和禁用拦截"]]) {
    await page.selectOption("#level", level);
    await expect(rows).toHaveCount(count);
    await expect(page.locator("td.verified", { hasText: label })).toHaveCount(count);
    await expect(page.locator("td.off")).toHaveCount(level === "both" ? 13 : count);
    if (level === "both") await expect(rows.filter({ hasText: "隐私填写" })).toContainText("未禁用");
  }
  await page.click("#reset");
  await page.locator('#sheets button[data-name="文档"]').click();
  await page.selectOption("#area", "开始");
  await expect(rows).toHaveCount(57);
  await expect(page.locator("td.verified")).toHaveCount(57);
  await expect(page.locator("tbody tr:has(button.related)")).toHaveCount(57);
  await page.click("#reset");
  await page.click("#gaps");
  await expect(rows).toHaveCount(73);
  await page.selectOption("#gapFilter","P1");
  await expect(rows).toHaveCount(36);
  await page.selectOption("#area","页面");
  await page.fill("#search","四种分节符");
  await expect(rows).toHaveCount(1);
  await page.getByRole("button",{name:"查看任务 335",exact:true}).click();
  await expect(page.locator("tbody tr[data-target]")).toContainText("分隔符");
  await page.click("#inventory");
  await page.selectOption("#level", "menu");
  await expect(rows).toHaveCount(4);
  await expect(rows.filter({ hasText: "菜单核对 · " })).toHaveCount(4);
  await page.selectOption("#level", "sample");
  await expect(rows).toHaveCount(142);
  await expect(rows.filter({ hasText: "同样本 · " })).toHaveCount(142);
  await expect(rows.filter({ hasText: "删除 14 个空格" })).toHaveCount(2);
  await expect(rows.filter({ hasText: "回绕" })).toHaveCount(2);
  await expect(rows.filter({ hasText: "确认 3 处" })).toHaveCount(1);
  await page.selectOption("#level", "pending");
  const pending = await rows.count();
  await page.selectOption("#level", "pass");
  await expect(rows).toHaveCount(total - pending);

  await page.click("#regions");
  const totals = await rows.evaluateAll(list => list.reduce((n,row) => {
    const cells = row.querySelectorAll("td");
    return [n[0] + Number(cells[2].textContent), n[1] + Number(cells[4].textContent)];
  }, [0,0]));
  expect(totals).toEqual([total, pending]);
  await page.selectOption("#coverage", "none");
  if (await rows.count()) await expect(page.locator("td.verified").first()).toHaveText("0");
  else await expect(page.locator("#empty")).toBeVisible();
  await page.selectOption("#coverage", "all");
  await expect(page.getByText("只看待补", { exact: true })).toHaveCount(0);
  await page.selectOption("#coverage", "some");
  await page.setViewportSize({ width: 390, height: 844 });
  expect(await page.evaluate(() => document.body.scrollWidth)).toBe(390);
  if (pending) {
    const firstPending = Number(await rows.first().locator("td").nth(4).innerText());
    await rows.first().getByRole("button", {name:"只看待补"}).click();
    await expect(rows).toHaveCount(firstPending);
    await expect(page.locator("td.verified")).toHaveCount(0);
  } else {
    await expect(rows).toHaveCount(0);
    await expect(page.locator("#empty")).toBeVisible();
    await expect(page.locator("#export")).toBeDisabled();
    await page.selectOption("#coverage", "all");
    const firstTotal = Number(await rows.first().locator("td").nth(2).innerText());
    await rows.first().getByRole("button", {name:"全部控件"}).click();
    await expect(rows).toHaveCount(firstTotal);
    await expect(page.locator("td.verified")).toHaveCount(firstTotal);
  }
  await page.setViewportSize({width:1440,height:960});

  await page.locator('#sheets button[data-name="工作台"]').click();
  await expect(page.locator("td.verified")).toHaveCount(177);
  await page.click("#reset");
  await page.click("#compare");
  const countTasks = await rows.count();
  let partition = 0;
  for (const state of ["unmapped", "pending", "linked"]) {
    await page.selectOption("#taskEvidence", state);
    const size = await rows.count();
    partition += size;
    if (!size) {
      await expect(page.locator("#empty")).toBeVisible();
      await expect(page.locator("#export")).toBeDisabled();
      continue;
    }
    const [file] = await Promise.all([page.waitForEvent("download"), page.click("#export")]);
    const csv = await readFile(await file.path(), "utf8");
    const lines = csv.split("\r\n").slice(1);
    expect(lines).toHaveLength(size);
    for (const line of lines) {
      if (line.includes('"查找、上下匹配、替换、全部替换"')) expect(line).toContain('"同样本实测 6/14 个入口');
      else if (line.includes('"底栏四种字数统计"')) expect(line).toContain('"同样本实测 5/5 个入口');
      else if (line.startsWith('"文档开始栏的历史、插入和工具","全文调整",')) expect(line).toContain('"同样本实测 15/20 个入口');
      else if (line.startsWith('"文档页面、引用与审阅等工具栏","效率工具",')) expect(line).toContain('"同样本实测 15/51 个入口');
      else if (/^"文档开始栏的[^"]+","(格式刷|清除格式|加粗|居中对齐|撤销|重做|增大字号|减小字号|斜体|下划线|删除线|左对齐|右对齐|两端对齐|分散对齐|增加缩进|减少缩进|项目符号|编号列表|待办事项|标题 [1-5]|正文)",/.test(line)) expect(line).toContain('"同样本实测 1/1 个入口');
      else if (line.startsWith('"文档开始栏的列表和段落","项目符号更多选项",')) expect(line).toContain('"同样本实测 10/55 个入口');
      else if (line.startsWith('"文档开始栏的列表和段落","数字编号更多选项",')) expect(line).toContain('"同样本实测 22/60 个入口');
      else if (line.startsWith('"文档开始栏的列表和段落","更多样式",')) expect(line).toContain('"同样本实测 23/27 个入口');
      else if (line.startsWith('"文档开始栏的列表和段落","调整行距",')) expect(line).toContain('"同样本实测 7/12 个入口');
      else if (line.startsWith('"文档开始栏的字体和颜色","字号",')) expect(line).toContain('"同样本实测 3/34 个入口');
      else if (line.startsWith('"文档开始栏的字符格式","下划线更多选项",')) expect(line).toContain('"同样本实测 3/9 个入口');
      else if (line.startsWith('"文档开始栏的字符格式","上标下标",')) expect(line).toContain('"同样本实测 3/3 个入口');
      else if (line.startsWith('"文档右键、表格与图片操作","划词快捷工具栏",')) expect(line).toContain('"同样本实测 3/15 个入口');
      else if (line.startsWith('"文档右键、表格与图片操作","划词快捷工具栏 · 下划线样式",')) expect(line).toContain('"同样本实测 1/8 个入口');
      else expect(line.endsWith('"待核对"')).toBe(true);
      if (state === "linked") expect(line).toContain(".spec.ts#L");
      if (state === "unmapped") expect(line).not.toContain(".spec.ts#L");
      expect(line.includes("未关联逐项断言")).toBe(state === "pending");
    }
  }
  expect(partition).toBe(countTasks);
  for (const [filter, size] of [["paired", 39], ["unpaired", countTasks - 39]]) {
    await page.selectOption("#taskEvidence", filter);
    await expect(rows).toHaveCount(size);
    const [file] = await Promise.all([page.waitForEvent("download"), page.click("#export")]);
    const lines = (await readFile(await file.path(), "utf8")).split("\r\n").slice(1);
    expect(lines).toHaveLength(size);
    expect(lines.every(line => line.endsWith('"待核对"') === (filter === "unpaired"))).toBe(true);
    if (filter === "paired") {
      await page.fill("#search", "更多样式");
      const quickStyles = rows.locator(".sample-steps").filter({hasText:"展开三段原文和 22 项快速样式对照"});
      await quickStyles.locator("summary").click();
      await expect(quickStyles.locator("pre")).toContainText("本期工作");
      await expect(quickStyles.locator("section")).toHaveCount(22);
      await expect(quickStyles.locator("section").filter({hasText:"明显引用"})).toContainText("1.52 厘米");
      await expect(quickStyles.locator("section").filter({hasText:"副标题"})).toContainText("大纲 2 级");
      const sequences = rows.locator(".sample-steps").filter({hasText:"展开字符样式的 8 组连续操作"});
      await sequences.locator("summary").click();
      await expect(sequences.locator("section")).toHaveCount(8);
      await expect(quickStyles).toContainText("#0F4761");
      await expect(sequences).toContainText("0.25 磅");
      await expect(sequences).toContainText("AaBb");
      await expect(sequences.locator("section").filter({hasText:"document/style-samples.spec.ts#L"})).toHaveCount(8);
      await expect(sequences.locator("section").first()).toContainText("仅 XYZ 是粗斜体");
      await page.fill("#search", "编号列表");
      await expect(rows.filter({hasText:"字符数随序号位数变化"}).locator(".sample-steps")).toHaveCount(1);
      await page.fill("#search", "");
    }
  }
  await page.click("#reset");
  await expect(rows).toHaveCount(countTasks);
  await expect(rows.filter({ hasText: "团队空间和安全管理" }).locator(".entry .jump")).toHaveCount(6);
  const crossFile = rows.filter({hasText:"跨文件动态引用"});
  await expect(crossFile.locator(".entry .jump")).toHaveCount(7);
  await expect(crossFile.locator(".entry")).toContainText("toolbar-workspace-importrange.spec.ts#L");
  const pageLock = rows.filter({ hasText: "幻灯片同页编辑" });
  await expect(pageLock.locator(".entry .jump")).toHaveCount(1);
  await expect(pageLock.locator(".entry")).toContainText("幻灯片 → 开始 · 页面工具 → 文本框");
  const sheetLinks = new Map([["表格任务总览",25],["表格图片与附件",9],["单元格移动",10],["表格链接与权限",14],["表格批注与右键",9],["表格跨账号保护",6]]);
  for (const topic of [...sheetLinks.keys(), "Excel 公式与仅值导出", "跨文件引用与计算", "在线 PDF", "在线流程图", "智能表", "在线收集表", "幻灯片、脑图与白板", "工作台和协作", "文档任务总览", "修订操作", "五类文件离线恢复", "数据透视表", "五类文件历史", "简约工具栏", "列表与段落", "字符格式", "字体与颜色", "历史与工具", "文档插入", "文档块菜单", "右键、表格与图片", "白板脑图与分区", "白板讨论与便签", "白板操作明细", "表格功能区", "表格操作明细", "表格开始栏", "表格插入", "幻灯片开始栏", "幻灯片插入", "导图编辑与文件", "文档文件与顶栏", "文档专业工具栏", "幻灯片放映与工具", "脑图插入", "白板操作栏", "白板选项", "函数菜单", "数据透视表", "图表与插入工具"]) {
    await page.click("#compare");
    const shortcut = page.locator("#topics button", { hasText: topic });
    await shortcut.click();
    const count = Number((await shortcut.innerText()).match(/\d+/)?.[0]);
    await expect(rows).toHaveCount(count);
    await expect(page.locator(".entry", { hasText: "待定位" })).toHaveCount(0);
    await page.locator(".entry summary").first().click();
    await page.locator("details:not(.entry) summary").first().click();
    await expect(page.locator("details a").first()).toHaveAttribute("href", /^https:\/\//);
    if (topic === "五类文件离线恢复") {
      await expect(rows).toHaveCount(5);
      for (const [index, kind] of ["文档", "表格", "幻灯片", "思维导图", "白板"].entries()) {
        const entries = rows.nth(index).locator(".entry");
        await expect(entries.locator(".jump")).toHaveCount(index === 0 ? 1 : 4);
        await expect(entries).toContainText(kind + " → 离线同步 → 下载本地草稿");
        await expect(entries).toContainText(index < 2 ? "offline-collaboration.spec.ts#L" : "offline-artifacts.spec.ts#L");
      }
    }
    if (topic === "数据透视表") {
      for (const [task, size] of [["逐层行列分组", 15], ["并排汇总指标", 7], ["行列分组小计", 3], ["多选筛选值", 11]]) {
        const controls = rows.filter({ has: page.getByText(task, { exact: true }) }).locator(".entry");
        await expect(controls.locator(".jump")).toHaveCount(size);
        await expect(controls).toContainText("spreadsheet/pivot.spec.ts#L");
      }
      const entry = rows.filter({ hasText: "权限与异常" }).locator(".entry");
      await expect(entry.locator(".jump")).toHaveCount(3);
      await expect(entry.locator("strong", { hasText: "已验证操作和禁用拦截" })).toHaveCount(3);
      await expect(entry).toContainText("spreadsheet/pivot.spec.ts#L");
    }
    if (topic === "幻灯片、脑图与白板") {
      await expect(rows).toHaveCount(11);
      await expect(rows.locator("details.entry")).toHaveCount(11);
      for (const [index, total] of [3,7,12,5,5,7,5,5,4,4,8].entries()) {
        await expect(rows.nth(index).locator(".entry .jump")).toHaveCount(total);
      }
    }
    if (topic === "Excel 公式与仅值导出") {
      await expect(rows).toHaveCount(7);
      for (const [index,total] of [2,2,4,4,5,3,5].entries()) {
        await expect(rows.nth(index).locator(".entry .jump")).toHaveCount(total);
        await expect(rows.nth(index)).toContainText("spreadsheet/workbook.spec.ts#L");
        if (index >= 4) await expect(rows.nth(index)).toContainText("toolbar-workspace-importrange.spec.ts#L");
      }
    }
    if (topic === "跨文件引用与计算") {
      await expect(rows).toHaveCount(8);
      for (const [index,total] of [3,3,3,3,1,7,2,1].entries()) {
        await expect(rows.nth(index).locator(".entry .jump")).toHaveCount(total);
        await expect(rows.nth(index)).toContainText("toolbar-workspace-importrange.spec.ts#L");
      }
      await expect(page.locator(".entry", {hasText:"未关联逐项断言"})).toHaveCount(0);
    }
    if (topic === "在线 PDF") {
      await expect(rows).toHaveCount(12);
      for (const [index,total] of [4,4,5,4,4,4,5,1,4,4,3,8].entries()) {
        await expect(rows.nth(index).locator(".entry .jump")).toHaveCount(total);
        await expect(rows.nth(index)).toContainText(index === 11 ? "toolbar-workspace-office.spec.ts#L" : "toolbar-workspace-pdf.spec.ts#L");
      }
      await expect(rows.first().locator(".entry")).toContainText("替换原文");
      await expect(rows.first().locator(".entry")).toContainText("pdf-replace.spec.ts#L");
      for (const label of ["跨页选取", "框选区域"]) await expect(rows.nth(2).locator(".entry")).toContainText(label);
      await expect(page.locator('#sheets button[data-name="PDF"] small')).toHaveText("49");
      await expect(page.locator(".entry", {hasText:"未关联逐项断言"})).toHaveCount(0);
    }
    if (topic === "在线流程图") {
      await expect(rows).toHaveCount(11);
      for (const [index,total] of [2,2,2,106,1,3,11,2,22,2,2].entries()) {
        await expect(rows.nth(index).locator(".entry .jump")).toHaveCount(total);
      }
      await expect(rows.nth(8)).toContainText("whiteboard/diagram.spec.ts#L");
      await expect(page.locator(".entry", {hasText:"未关联逐项断言"})).toHaveCount(0);
    }
    if (topic === "智能表") {
      await expect(rows).toHaveCount(18);
      await expect(rows.locator(".entry")).toHaveCount(18);
      for (const [i,n] of [2,3,10,11,4,11,4,2,3,1,3,4,7,1,2,4,19,18].entries()) {
        await expect(rows.nth(i).locator(".entry .jump")).toHaveCount(n);
        if (n) await expect(rows.nth(i).locator(".entry")).toContainText(i<16?"toolbar-workspace-smart.spec.ts#L":"toolbar-workspace-automation.spec.ts#L");
      }
    }
    if (topic === "在线收集表") {
      await expect(rows).toHaveCount(13);
      await expect(rows.locator(".entry")).toHaveCount(13);
      for (const [i,n] of [7,10,6,8,10,3,4,10,10,4,5,6,2].entries()) {
        await expect(rows.nth(i).locator(".entry .jump")).toHaveCount(n);
        if (n) await expect(rows.nth(i).locator(".entry")).toContainText("toolbar-workspace-collections.spec.ts#L");
      }
    }
    if (topic === "工作台和协作") {
      await expect(rows).toHaveCount(11);
      await expect(rows.filter({hasText:"文件安全设置"}).locator(".entry .jump")).toHaveCount(55);
      await expect(rows.filter({hasText:"幻灯片和导图评论"}).locator(".entry .jump")).toHaveCount(44);
      await expect(rows.filter({hasText:"文件所有权转交"}).locator(".entry .jump")).toHaveCount(20);
      await expect(rows.filter({hasText:"成员选择、部门和全体成员权限"}).locator(".entry .jump")).toHaveCount(30);
      await expect(rows.filter({hasText:"成员权限、链接、二维码"}).locator(".entry .jump")).toHaveCount(95);
      await expect(rows.filter({hasText:"提及、通知、浏览及修订记录"}).locator(".entry")).toContainText("协作通知");
      await expect(rows.filter({ hasText: "共享空间、空间成员" }).locator(".entry .jump")).toHaveCount(48);
      await expect(rows.filter({ hasText: "个人文件夹与整夹导入" }).locator(".entry .jump")).toHaveCount(29);
      await expect(rows.filter({ hasText: "搜索文件名、类型" }).locator(".entry .jump")).toHaveCount(57);
      await expect(rows.filter({ hasText: "创建、模板" }).locator(".entry .jump")).toHaveCount(24);
      await expect(rows.filter({ hasText: "最近、收藏" }).locator(".entry .jump")).toHaveCount(9);
    }
    if (topic === "修订操作") {
      await expect(rows).toHaveCount(20);
      await expect(rows.locator("details.entry")).toHaveCount(20);
      await expect(page.locator(".entry .jump")).toHaveCount(71);
      await expect(rows.filter({ hasText: "清除字符格式" }).locator(".entry .jump")).toHaveCount(3);
      await expect(rows.filter({ hasText: "段落对齐修订" }).locator(".entry .jump")).toHaveCount(10);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (sheetLinks.has(topic)) {
      await expect(rows.locator("details.entry")).toHaveCount(sheetLinks.get(topic));
      if (topic === "表格批注与右键") {
        const preview = rows.filter({ hasText: "单击单元格预览多条讨论" }).locator(".entry");
        await expect(preview.locator(".jump")).toHaveCount(4);
        await expect(preview).toContainText("spreadsheet/reviews.spec.ts#L");
        await expect(rows.filter({ hasText: "等待工作簿同步时发送批注" }).locator(".entry")).toContainText("发送批注");
      }
      if (topic === "表格跨账号保护") {
        const downloads = rows.filter({ hasText: "受限编辑者请求不可见区域的数据" }).locator(".entry");
        await expect(downloads.locator(".jump")).toHaveCount(5);
        await expect(downloads).toContainText("spreadsheet/protection.spec.ts#L");
      }
      if (topic === "表格链接与权限") {
        for (const [name, count] of [["设置和编辑链接提示",8],["改动带链接公式的上游数值",4],["从第三方工具生成 XLSX",7]]) {
          const entry = rows.filter({ hasText: name }).locator(".entry");
          await expect(entry.locator(".jump")).toHaveCount(count);
          await expect(entry).toContainText("spreadsheet/links.spec.ts#L");
        }
        await expect(rows.filter({ hasText: "从第三方工具生成 XLSX" }).locator(".entry")).toContainText("工作台 → 工作区设置 · 导入 → 导入策略");
        const batch = rows.filter({ hasText: "给数字和公式加链接" });
        await expect(batch.locator(".entry .jump")).toHaveCount(36);
        await expect(batch.locator(".entry")).toContainText("批量编辑表内链接");
        await expect(batch.locator(".entry")).toContainText("spreadsheet/links.spec.ts#L");
        for (const task of ["表内链接导出", "导出和再导入"]) {
          await expect(rows.filter({ hasText: task }).locator(".entry")).toContainText("导出 Excel (.xlsx)");
        }
        await expect(rows.filter({ hasText: "选择在线文档" }).locator(".entry")).toContainText("跳过空白单元格");
      }
      if (topic === "单元格移动") {
        const monthly = rows.filter({ hasText: "月度销量 XLSX 样表" }).locator(".entry");
        await expect(monthly.locator(".jump")).toHaveCount(3);
        await expect(monthly).toContainText("spreadsheet/shift.spec.ts#L");
        await expect(monthly).toContainText("导出 Excel (.xlsx)");
        for (const task of ["键盘和小窗口", "保存期间断网", "跨表公式、命名区域和图表", "会拆开合并格、挤出数据或触及保护的移动"]) {
          const entry = rows.filter({ hasText: task }).locator(".entry");
          await expect(entry.locator(".jump")).toHaveCount(2);
          await expect(entry).toContainText("spreadsheet/shift.spec.ts#L");
        }
      }
      if (topic === "表格图片与附件") {
        for (const [title, total] of [["右键复制图片", 3], ["对带图片和文件的记录排序", 6],
          ["受限成员查看和下载", 3], ["处理失败与并发变更", 3], ["下载再导入 XLSX", 3]]) {
          const entry = rows.filter({ hasText: title }).locator(".entry");
          await expect(entry.locator(".jump")).toHaveCount(total);
          await expect(entry).toContainText("spreadsheet/media.spec.ts#L");
        }
      }
      if (topic === "表格任务总览") {
        const save = rows.filter({ hasText: "保存期间切换选区" }).locator(".entry");
        await expect(save).toContainText("spreadsheet/input-integrity.spec.ts#L");
        await expect(save).toContainText("spreadsheet/media.spec.ts#L");
        const collection = rows.filter({ hasText: "关联或新建收集表" });
        await expect(collection.locator(".entry .jump")).toHaveCount(80);
        await expect(collection.locator(".entry")).toContainText("toolbar-workspace-collections.spec.ts#L");
        await expect(collection.locator(".entry")).toContainText("工作台 → 在线文档 → 收集表");
        const privacy = rows.filter({ hasText: "隐私填写" });
        await expect(privacy.locator(".entry .jump")).toHaveCount(5);
        await expect(privacy.locator(".entry")).toContainText("toolbar-workspace-privacy.spec.ts#L");
        await expect(rows.filter({ hasText: "图表导出及再导入" }).locator(".entry .jump")).toHaveCount(3);
        await expect(rows.filter({ hasText: "简约、经典、隐藏及恢复" }).locator(".entry")).toContainText("工具栏切换");
      }
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "文档任务总览" || topic === "五类文件历史") {
      const history = topic === "五类文件历史";
      await expect(rows).toHaveCount(history ? 7 : 28);
      await expect(page.locator(".entry")).toHaveCount(history ? 7 : 28);
      if (history) await expect(page.locator(".entry .jump")).toHaveCount(130);
      else {
        await expect(rows.filter({ hasText: "限制编辑、受保护区域" }).locator(".entry .jump")).toHaveCount(13);
        await expect(rows.filter({ hasText: "新建批注、回复、建议及接受拒绝" }).locator(".entry .jump")).toHaveCount(84);
        await expect(rows.filter({ hasText: "底栏四种字数统计" })).toContainText("同样本实测 5/5 个入口");
        await expect(rows.filter({ hasText: "查找、上下匹配、替换、全部替换" })).toContainText("同样本实测 6/14 个入口");
        const steps = rows.filter({ hasText: "底栏四种字数统计" }).locator(".sample-steps");
        await steps.locator("summary").click();
        await expect(steps.locator("pre")).toHaveText("中文，Ab ab AB。\n测试 Abc 123!");
        await expect(steps.locator("section")).toHaveCount(6);
        await expect(steps.locator("section").last()).toContainText("16、14、23、19");
        await steps.locator("summary").click();
        const outline = rows.filter({ hasText: "目录、大纲、书签、题注、脚注、尾注" }).locator(".entry");
        await expect(outline.locator(".jump")).toHaveCount(14);
        await expect(outline).toContainText("应用大纲");
        const boxes = rows.filter({has:page.getByText("文本框、艺术字和更多插入",{exact:true})});
        await expect(boxes.locator(".entry .jump")).toHaveCount(148);
        await expect(boxes.locator(".entry")).toContainText("文本框文字环绕");
        await expect(rows.filter({hasText:"流程图和思维导图关联"}).locator(".entry .jump")).toHaveCount(20);
        await expect(rows.filter({hasText:"插入图片、表格、形状、公式"}).locator(".entry .jump")).toHaveCount(17);
        const bands = rows.filter({ hasText: "分节、首页与奇偶页页眉页脚" });
        await expect(bands.locator(".entry .jump")).toHaveCount(25);
        await expect(bands.locator(".entry")).toContainText("本节分栏");
        await expect(bands.locator(".entry")).toContainText("合并到上一节");
        await expect(bands.locator(".entry")).toContainText("section-bands.spec.ts#L");
        const toc = rows.filter({ hasText: "目录设置、标题联动与跨节页码" });
        const paper = rows.filter({ hasText: "页边距、方向、纸型、页眉页脚、分页" });
        await expect(paper.locator(".entry .jump")).toHaveCount(17);
        for (const label of ["批量设置", "确认全部设置", "取消全部设置"]) await expect(paper.locator(".entry")).toContainText(label);
        await expect(toc.locator(".entry .jump")).toHaveCount(16);
        for (const label of ["目录字体", "前导符"]) await expect(toc.locator(".entry")).toContainText(label);
        await expect(toc.locator(".entry")).toContainText("分页和打印时显示页码");
        await expect(toc.locator(".entry")).toContainText("toc.spec.ts#L");
        const paged = rows.filter({ hasText: "可编辑分页与标尺" });
        await expect(paged.locator(".entry .jump")).toHaveCount(17);
        await expect(paged.locator(".entry")).toContainText("document/ruler.spec.ts#L");
        await expect(paged.locator(".entry")).toContainText("paged-editor.spec.ts#L");
        const columns = rows.filter({ hasText: "多栏分页预览、翻页和打印" });
        await expect(columns.locator(".entry .jump")).toHaveCount(6);
        await expect(columns.locator(".entry")).toContainText("column-pagination.spec.ts#L");
        const appearance = rows.filter({ hasText: "分栏、页面底纹、水印" });
        await expect(appearance.locator(".entry .jump")).toHaveCount(33);
        for (const label of ["宽松型", "密集型"]) await expect(appearance.locator(".entry")).toContainText(label);
        await expect(appearance.locator(".entry")).toContainText("偏左（左窄右宽）");
        await expect(appearance.locator(".entry")).toContainText("水印不透明度");
        await expect(rows.filter({ hasText: "Markdown 快捷输入" }).locator(".entry .jump")).toHaveCount(3);
      }
    }
    if (["文档专业工具栏", "文档文件与顶栏", "幻灯片放映与工具"].includes(topic)) {
      const slides = topic === "幻灯片放映与工具";
      if (topic === "文档专业工具栏") {
        const efficiency = rows.filter({has:page.getByRole("cell",{name:"效率工具",exact:true})});
        await expect(efficiency.locator(".entry .jump")).toHaveCount(51);
        await expect(efficiency.locator(".sample-steps section")).toHaveCount(15);
        await expect(efficiency.locator(".sample-steps section.difference")).toContainText("两个尾页");
        await expect(efficiency.locator(".sample-steps pre")).toContainText("a@b.com");
        await expect(efficiency.locator(".sample-steps pre")).toContainText("第四段");
        await expect(efficiency.locator(".entry")).toContainText("document/plugins.spec.ts#L");
        await expect(efficiency.locator(".entry")).toContainText("document/full-adjust.spec.ts#L");
        const tools = rows.filter({has:page.getByRole("cell",{name:"转换与图片",exact:true})});
        await expect(tools.locator(".entry .jump")).toHaveCount(147);
        await expect(tools.locator(".entry")).toContainText("背景透明度百分比");
        const view = rows.filter({has:page.getByRole("cell",{name:"视图",exact:true})});
        await expect(view.locator(".entry .jump")).toHaveCount(39);
        await expect(view.locator(".entry")).toContainText("智能反色");
        await expect(tools.locator(".entry")).toContainText("document/batch-images.spec.ts#L");
      }
      await expect(rows).toHaveCount(slides ? 17 : topic === "文档专业工具栏" ? 7 : 6);
      await expect(page.locator(".entry .jump")).toHaveCount(slides ? 119 : topic === "文档专业工具栏" ? 350 : 56);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "导图编辑与文件") {
      await expect(rows).toHaveCount(19);
      await expect(page.locator(".entry .jump")).toHaveCount(215);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "文档块菜单") {
      await expect(rows).toHaveCount(34);
      await expect(page.locator(".entry .jump")).toHaveCount(34);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
      await expect(page.locator(".entry strong", { hasText: "已验证操作和禁用拦截" })).toHaveCount(2);
    }
    if (topic === "右键、表格与图片") {
      await expect(rows).toHaveCount(27);
      await expect(page.locator(".entry .jump")).toHaveCount(194);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
      await expect(page.locator(".entry strong", { hasText: "仅验证禁用拦截" })).toHaveCount(2);
      await expect(page.locator(".entry strong", { hasText: "已验证操作和禁用拦截" })).toHaveCount(9);
    }
    if (topic === "白板脑图与分区" || topic === "白板讨论与便签") {
      const expected = topic === "白板脑图与分区" ? [4,2,3,7,2,3,6,18,15] : [19,1,21,2,3,9];
      await expect(rows).toHaveCount(expected.length);
      for (const [index, size] of expected.entries()) {
        await expect(rows.nth(index).locator(".entry .jump")).toHaveCount(size);
      }
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "白板操作明细") {
      await expect(rows).toHaveCount(50);
      await expect(page.locator(".entry .jump")).toHaveCount(600);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
      await expect(page.locator(".entry strong", { hasText: "仅验证禁用拦截" })).toHaveCount(12);
      await expect(page.locator(".entry strong", { hasText: "已验证操作和禁用拦截" })).toHaveCount(11);
      for (const name of ["顶栏", "主工具栏", "文件菜单", "视图与历史", "图形库", "画笔设置", "分享与授权"]) {
        const row = rows.filter({ has: page.getByRole("cell", { name, exact: true }) });
        await expect(row).toHaveCount(1);
        await expect(row).not.toContainText("未关联逐项断言");
      }
    }
    if (topic === "文档插入") {
      await expect(rows).toHaveCount(19);
      const cloud = rows.filter({ has: page.getByRole("cell", { name: "微云文件", exact: true }) });
      await expect(cloud.locator(".entry")).toContainText("document/cloud-files.spec.ts#L");
      await expect(cloud.locator(".entry")).toContainText("微云分享链接");
      for (const [item, count] of [["形状",198],["内容块",7],["控件",4],["分隔线",7],["分隔符",8],["页眉页脚及页码",2],["尾注及脚注",4],["腾讯文档",6],["微云文件",12]]) {
        const row=rows.filter({has:page.getByRole("cell",{name:item,exact:true})});
        await expect(row.locator(".entry .jump")).toHaveCount(count);
      }
      const gallery = rows.filter({ has: page.getByRole("cell", { name: "形状", exact: true }) });
      for (const name of ["生成图片","导出 Word (.docx)","导出网页 (.html)","打印 / 另存 PDF","导出 OFD"]) {
        await expect(gallery.locator(".entry")).toContainText(name);
      }
      const comment = rows.filter({ has: page.getByRole("cell", { name: "批注", exact: true }) });
      await expect(comment).toHaveCount(1);
      await expect(comment.locator(".entry")).toContainText("文档 → 插入 → 批注");
      await expect(comment.locator(".entry")).toContainText("文档 → 审阅 → 新建批注");
      await expect(comment.locator(".entry")).toContainText("document/context-settings.spec.ts#L");
    }
    if (topic === "表格功能区") {
      await expect(rows).toHaveCount(8);
      for (const row of await rows.all()) {
        const title = await row.locator("td").nth(1).textContent();
        const count = Number(title.match(/（(\d+)）$/)?.[1]);
        expect(count).toBeGreaterThan(0);
        await expect(row.locator(".entry .jump")).toHaveCount(count);
      }
    }
    if (topic === "表格操作明细") {
      await expect(rows).toHaveCount(68);
      await expect(rows.filter({ has: page.getByText("透视表结果区", { exact: true }) }).locator(".jump")).toHaveCount(1);
      await expect(rows.filter({ has: page.getByText("透视表多字段", { exact: true }) }).locator(".jump")).toHaveCount(17);
      await expect(rows.filter({ has: page.getByText("透视表多选筛选", { exact: true }) }).locator(".jump")).toHaveCount(8);
      const status = rows.filter({ has: page.getByText("状态栏", { exact: true }) }).locator(".entry");
      await expect(status.locator(".jump")).toHaveCount(5);
      await expect(status).toContainText("spreadsheet/data-view.spec.ts#L");
      await expect(page.locator(".entry .jump")).toHaveCount(1126);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
      await expect(page.locator(".entry strong", { hasText: "仅验证禁用拦截" })).toHaveCount(16);
    }
    if (topic === "幻灯片插入") {
      await expect(rows).toHaveCount(13);
      await expect(rows.locator(".entry .jump")).toHaveCount(139);
      for (const [item, n] of [["模板页面",13],["整套模板",9],["表格",37],["图表",11],["图片",28],["连接线",2],["链接",16],["在线文档",6],["页脚页码",8]]) {
        const row = rows.filter({ has: page.getByText(item,{exact:true}) });
        await expect(row.locator(".entry .jump")).toHaveCount(n);
      }
      const picture = rows.filter({has:page.getByText("图片",{exact:true})});
      await expect(picture.locator(".entry")).toContainText("恢复原图");
      await expect(picture.locator(".entry")).toContainText("image-crop.spec.ts#L");
      const chart = rows.filter({has:page.getByText("图表",{exact:true})});
      await expect(chart.locator(".entry")).toContainText("应用图表数据");
      await expect(chart.locator(".entry")).toContainText("chart-data.spec.ts#L");
      const hyperlink = rows.filter({has:page.getByText("链接",{exact:true})});
      await expect(hyperlink.locator(".entry")).toContainText("移除链接");
      await expect(hyperlink.locator(".entry")).toContainText("text-links.spec.ts#L");
      const numbers = rows.filter({ has: page.getByText("页脚页码",{exact:true}) });
      await expect(numbers.locator(".entry")).toContainText("slide-numbers.spec.ts#L");
      await expect(numbers.locator(".entry")).toContainText("批量添加时跳过首页");
    }
    if (topic === "幻灯片开始栏") {
      await expect(rows).toHaveCount(34);
      await expect(page.locator(".entry .jump")).toHaveCount(115);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
      await expect(page.locator(".entry strong", { hasText: "已验证操作和禁用拦截" })).toHaveCount(41);
    }
    if (topic === "表格开始栏") {
      await expect(rows).toHaveCount(40);
      await expect(page.locator(".entry .jump")).toHaveCount(271);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "简约工具栏") {
      await expect(rows).toHaveCount(46);
      await expect(page.locator(".entry .jump")).toHaveCount(534);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "列表与段落") {
      await expect(rows).toHaveCount(24);
      await expect(page.locator(".entry .jump")).toHaveCount(271);
      const paragraph=rows.filter({has:page.getByRole("cell",{name:"段落设置",exact:true})});
      await expect(paragraph.locator(".entry .jump")).toHaveCount(69);
      await expect(paragraph.locator(".entry")).toContainText("document/line-alignment.spec.ts#L");
      await expect(paragraph.locator(".entry")).toContainText("document/paragraph-measures.spec.ts#L");
      await expect(paragraph.locator(".entry")).toContainText("document/outline-level.spec.ts#L");
      await expect(paragraph.locator(".entry")).toContainText("document/paragraph-spacing.spec.ts#L");
      await expect(paragraph.locator(".entry")).toContainText("document/paged-editor.spec.ts#L");
      for (const [name, count] of [["项目符号更多选项", 55], ["数字编号更多选项", 60]]) {
        const menu = rows.filter({has: page.getByRole("cell", {name, exact:true})});
        await expect(menu.locator(".entry .jump")).toHaveCount(count);
        if (name === "数字编号更多选项") {
          for (const label of ["继续前一列表", "重新开始编号"]) await expect(menu.locator(".entry")).toContainText(label);
        }
        await expect(menu.locator(".sample-steps section")).toHaveCount(count===55?9:21);
        await expect(menu.locator(".entry")).toContainText("document/outline-lists.spec.ts#L");
      }
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "字体与颜色") {
      await expect(rows).toHaveCount(11);
      await expect(page.locator(".entry .jump")).toHaveCount(592);
      const fontDialog = rows.filter({has:page.getByRole("cell",{name:"字体设置",exact:true})});
      await expect(fontDialog.locator(".entry .jump")).toHaveCount(168);
      await expect(fontDialog.locator(".entry")).toContainText("document/character-formatting.spec.ts#L");
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "历史与工具") {
      await expect(rows).toHaveCount(12);
      await expect(page.locator(".entry .jump")).toHaveCount(357);
      const phonetic = rows.filter({has:page.getByRole("cell",{name:"拼音指南",exact:true})});
      await expect(phonetic.locator(".entry .jump")).toHaveCount(44);
      await expect(phonetic.locator(".entry")).toContainText("document/phonetic.spec.ts#L");
      const quick = rows.filter({has:page.getByRole("cell",{name:"插入菜单",exact:true})});
      await expect(quick.locator(".entry .jump")).toHaveCount(254);
      await expect(quick.locator(".entry")).toContainText("document/quick-insert.spec.ts#L");
      const extensions = rows.filter({has:page.getByRole("cell",{name:"插件",exact:true})});
      await expect(extensions.locator(".entry .jump")).toHaveCount(21);
      await expect(extensions.locator(".entry")).toContainText("document/plugins.spec.ts#L");
      const adjust = rows.filter({has: page.getByRole("cell", {name: "全文调整", exact: true})});
      await expect(adjust.locator(".entry .jump")).toHaveCount(20);
      await adjust.locator(".sample-steps summary").click();
      await expect(adjust.locator(".sample-steps section")).toHaveCount(15);
      await expect(adjust.locator(".sample-steps section.difference")).toContainText("15 到 13 再到 12");
      await expect(adjust.locator(".sample-steps")).toContainText("左 2 右 3");
      await expect(adjust.locator(".sample-steps")).toContainText("再次检测剩 1 处");
      expect(await adjust.locator(".sample-steps pre").textContent()).toMatch(/^  中文A1测试  Hello  world/);
      await expect(adjust.locator(".sample-steps")).toContainText("14 个空格");
      await expect(adjust.locator(".entry")).toContainText("document/full-adjust.spec.ts#L");
      const convert = rows.filter({has: page.getByRole("cell", {name: "PDF转换", exact: true})});
      await expect(convert.locator(".entry .jump")).toHaveCount(11);
      await expect(convert.locator(".entry")).toContainText("toolbar-workspace-office.spec.ts#L");
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "字符格式") {
      await expect(page.locator(".entry .jump")).toHaveCount(34);
      await expect(rows.filter({has:page.getByRole("cell",{name:"格式刷",exact:true})}).locator(".entry")).toContainText("document/format-painter.spec.ts#L");
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "函数菜单" || topic === "白板选项") {
      await expect(page.locator(".entry .jump")).toHaveCount(topic === "函数菜单" ? 110 : 160);
      await expect(page.locator(".entry", { hasText: "未关联逐项断言" })).toHaveCount(0);
    }
    if (topic === "白板操作栏") {
      await expect(page.locator(".entry")).toHaveCount(15);
      await expect(page.locator(".entry .jump")).toHaveCount(20);
    }
    const [download] = await Promise.all([page.waitForEvent("download"), page.click("#export")]);
    const csv = await readFile(await download.path(), "utf8");
    expect(csv.split("\r\n")).toHaveLength(count + 1);
    await page.setViewportSize({ width: 390, height: 844 });
    expect(await page.evaluate(() => document.body.scrollWidth)).toBe(390);
    await page.locator(".entry .jump").first().click();
    await expect(page.locator("#inventory")).toHaveAttribute("aria-pressed", "true");
    await expect(page.locator("#area")).not.toHaveValue("");
    const target = page.locator("tbody tr[data-target]");
    await expect(target).toBeFocused();
    const back = target.locator("button.related").first();
    await expect(back).toBeVisible();
    await back.click();
    await expect(page.locator("#compare")).toHaveAttribute("aria-pressed", "true");
    await expect(page.locator("tbody tr[data-target]")).toBeFocused();
    expect(csv).toContain("对应本地入口");
    expect(csv).toContain(".spec.ts#L");
    expect(csv).toContain("https://");
    await page.setViewportSize({ width: 1440, height: 960 });
  }
  await page.click("#ribbon");
  await expect(rows).toHaveCount(145);
  await expect(rows.locator("button.related")).toHaveCount(144);
  await expect(rows.locator(".sample-steps")).toHaveCount(27);
  const gallery = rows.filter({has: page.getByRole("button",{name:"数字编号更多选项",exact:true})}).locator(".sample-steps");
  await gallery.locator("summary").click();
  await expect(gallery.locator("pre")).toContainText("项目概览\n本期工作\n交付清单\n下期计划");
  await expect(gallery.locator("section")).toHaveCount(21);
  await expect(gallery).toContainText("20、20、34、30");
  const lists = rows.filter({has: page.getByRole("button",{name:"编号列表",exact:true})}).locator(".sample-steps");
  await lists.locator("summary").click();
  await expect(lists.locator("pre")).toHaveText("甲段开头\n乙段中间\n丙段末尾");
  await expect(lists.locator("section")).toHaveCount(3);
  await expect(lists).toContainText("14、14、18、16");
  await expect(lists).toContainText("5、5、6、5");
  const paragraphs = rows.filter({has: page.getByRole("button",{name:"增加缩进",exact:true})}).locator(".sample-steps");
  await paragraphs.locator("summary").click();
  await expect(paragraphs.locator("pre")).toHaveText("甲段开头\n乙段中间\n丙段末尾");
  await expect(paragraphs.locator("section")).toHaveCount(8);
  await expect(paragraphs).toContainText("−3.5 到 −1.5");
  await expect(paragraphs).toContainText("1.15、1.3、1.5、2、3、1");
  const characters = rows.filter({has: page.getByRole("button",{name:"删除线",exact:true})}).locator(".sample-steps");
  await characters.locator("summary").click();
  await expect(characters.locator("pre")).toHaveText("甲乙丙丁戊己庚辛");
  await expect(characters.locator("section")).toHaveCount(9);
  await expect(characters).toContainText("10.5 到 11.5");
  await expect(characters).toContainText("点线、波浪线、无、双线");
  const paint = rows.filter({has:page.getByRole("button",{name:"格式刷",exact:true})}).locator(".sample-steps");
  await paint.locator("summary").click();
  await expect(paint.locator("pre")).toContainText("甲段开头\n乙段中间\n丙段末尾");
  await expect(paint.locator("section")).toHaveCount(6);
  await expect(paint).toContainText("一次撤销恢复刷前全部段落");
  for(const [name,count] of [["状态不同",0],["缺少入口",0],["不适用",1],["不同名称",19],["同名入口",125]]){
    await page.selectOption("#match",name);
    await expect(rows).toHaveCount(count);
  }
  await page.click("#reset");
  for(const [name,query,area] of [["字号","腾讯字号第 15 项","开始 · 字号"],["字体设置","腾讯字号第15项","字体设置 · 预设字号"]]){
    await page.fill("#search",query);
    await expect(rows).toHaveCount(2);
    const choices=rows.filter({has:page.getByRole("button",{name,exact:true})});
    await expect(rows.locator(".subtools summary")).toHaveText(["本地操作 · 1 / 33 处入口","本地操作 · 1 / 167 处入口"]);
    await expect(choices.locator(".subtools")).toContainText("10.5 磅 · 回显 五号");
    await choices.getByRole("button",{name:"10.5",exact:true}).click();
    await expect(page.locator("#area")).toHaveValue(area);
    await expect(page.locator("tr[data-target]")).toContainText("document/character-formatting.spec.ts#L");
    await page.click("#ribbon");
  }
  for(const [query,name,area] of [
    ["腾讯多级编号第2行第3列","逐级数字平齐","开始 · 数字编号库"],
    ["腾讯项目符号第2行第2列","空心圆分级","开始 · 项目符号库"],
  ]){
    await page.fill("#search",query);
    await expect(rows).toHaveCount(1);
    await expect(rows.locator(".subtools button")).toHaveCount(1);
    await rows.getByRole("button",{name,exact:true}).click();
    await expect(page.locator("#area")).toHaveValue(area);
    await expect(page.locator("tr[data-target]")).toContainText("document/list-gallery-samples.spec.ts#L");
    await page.click("#ribbon");
  }
  await page.fill("#search","取消西文独立字体");
  await expect(rows).toHaveCount(1);
  await rows.getByRole("button",{name:"使用中文字体",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("字体设置 · 西文字体");
  await expect(page.locator("tr[data-target]")).toContainText("document/font-advanced.spec.ts#L");
  await page.click("#ribbon");
  await page.fill("#search","腾讯字体设置第九种线型");
  await expect(rows).toHaveCount(1);
  await rows.getByRole("button",{name:/双波浪线/}).click();
  await expect(page.locator("#area")).toHaveValue("字体设置 · 下划线线型");
  await expect(page.locator("tr[data-target]")).toContainText("document/font-advanced.spec.ts#L");
  await page.click("#ribbon");
  await page.fill("#search","0.35 毫米");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("1 / 167");
  await rows.getByRole("button",{name:"毫米",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("字体设置 · 间距单位");
  await expect(page.locator("tr[data-target]")).toContainText("document/font-advanced.spec.ts#L");
  await page.click("#ribbon");
  for(const [term,name,area,total] of [
    ["六位色值逐字输入","Hex","开始 · 字体颜色",83],
    ["半透明底纹保留原选区","不透明度 A","开始 · 底纹颜色",83],
    ["十五色之外的自定义高亮","扩展色板","开始 · 文字高亮",99],
    ["方向键调节线色","饱和度和明度","字体设置 · 下划线颜色",167],
  ]){
    await page.fill("#search",term);
    await expect(rows).toHaveCount(1);
    await expect(rows.locator(".subtools summary")).toContainText("1 / "+total);
    await rows.locator(".subtools").getByRole("button",{name,exact:true}).click();
    await expect(page.locator("#area")).toHaveValue(area);
    await expect(page.locator("tr[data-target]")).toContainText("document/color-mixer.spec.ts#L");
    await page.click("#ribbon");
  }
  for(const [term,name,area] of [
    ["双字符共用一个菱形圈","21","拼音指南 · 带圈字符"],
    ["未选基准文字时取消提示","取消","拼音指南 · 空选区"],
    ["按上下文识别多音字","拼音指南","开始 · 拼音指南"],
    ["单元格内选取行字","逐字读音","拼音指南 · 上方注音"],
    ["跨组校对后一次撤销","下一组","拼音指南 · 上方注音"],
  ]){
    await page.fill("#search",term);
    await expect(rows).toHaveCount(1);
    await expect(rows.locator(".subtools summary")).toContainText("1 / 43");
    await rows.locator(".subtools").getByRole("button",{name,exact:true}).click();
    await expect(page.locator("#area")).toHaveValue(area);
    await expect(page.locator("tr[data-target]")).toContainText(area.endsWith("带圈字符") || area.endsWith("空选区") ? "document/enclosure.spec.ts#L" : "document/phonetic.spec.ts#L");
    await page.click("#ribbon");
  }
  for(const [term,name,area] of [
    ["拖出标尺删除","小数点对齐式制表位","标尺 · 制表位类型"],
    ["纵尺随分页滚动","调整上页边距","页面 · 标尺"],
  ]){
    await page.fill("#search",term);
    await expect(rows).toHaveCount(1);
    await expect(rows.locator(".subtools summary")).toContainText("1 / 12");
    await rows.getByRole("button",{name,exact:true}).click();
    await expect(page.locator("#area")).toHaveValue(area);
    await expect(page.locator("tr[data-target]")).toContainText("document/ruler.spec.ts#L");
    await page.click("#ribbon");
  }
  for (const [term, name, source] of [
    ["连续标题随正文换栏", "与下段同页", "paged-editor"],
    ["不等宽栏保护首尾两行", "孤行控制", "paragraph-spacing"],
  ]) {
    await page.fill("#search",term);
    await expect(rows).toHaveCount(1);
    await expect(rows.locator(".subtools summary")).toContainText("1 / 68");
    await rows.getByRole("button",{name,exact:true}).click();
    await expect(page.locator("#area")).toHaveValue("开始 · 换行和分页");
    await expect(page.locator("tr[data-target]")).toContainText("document/"+source+".spec.ts#L");
    await page.click("#ribbon");
  }
  await page.fill("#search","整篇文档应用双网格");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("1 / 11");
  await rows.getByRole("button",{name:"指定行和字符网格",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("页面设置 · 网格类型");
  await expect(page.locator("tr[data-target]")).toContainText("document/document-grid.spec.ts#L");
  await page.click("#ribbon");
  for (const term of ["对齐金额小数点","网页复制与长图引导线"]) {
    await page.fill("#search",term);
    await expect(rows).toHaveCount(1);
    await expect(rows.locator(".subtools summary")).toContainText("1 / 68");
    await rows.getByRole("button",{name:"小数点对齐",exact:true}).click();
    await expect(page.locator("#area")).toHaveValue("段落设置 · 制表位");
    await expect(page.locator("tr[data-target]")).toContainText("document/paragraph-tabs.spec.ts#L");
    await page.click("#ribbon");
  }
  await page.fill("#search","左侧单位");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("1 / 68");
  await rows.getByRole("button",{name:"左侧单位",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("开始 · 段落设置");
  await expect(page.locator("tr[data-target]")).toContainText("document/paragraph-measures.spec.ts#L");
  await page.click("#ribbon");
  await page.fill("#search","文本对齐方式");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("1 / 68");
  await rows.getByRole("button",{name:"文本对齐方式",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("开始 · 中文版式");
  await expect(page.locator("tr[data-target]")).toContainText("document/line-alignment.spec.ts#L");
  await page.click("#ribbon");
  await page.fill("#search","腾讯会议");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".insert-item button:enabled")).toHaveCount(29);
  await expect(rows.locator(".insert-details")).toContainText("不创建会议");
  await rows.getByRole("button",{name:"会议链接",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("快捷插入");
  await expect(page.locator("tr[data-target]")).toContainText("document/quick-insert.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","框内文字对齐");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("1 / 138");
  await rows.getByRole("button",{name:"框内文字对齐",exact:true}).click();
  await expect(page.locator("tr[data-target]")).toContainText("document/text-box.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","textArchUpPour");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("3 / 138");
  const arches=rows.getByRole("button",{name:"上弧",exact:true});
  await expect(arches).toHaveCount(3);
  await expect(arches.first().locator("..")).toContainText("弯曲 3 行 1 列");
  await arches.first().click();
  await expect(page.locator("tr[data-target]")).toContainText("document/word-art.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","对象居右");
  await expect(rows).toHaveCount(2);
  for (const kind of ["文本框","形状"]) {
    const action = rows.getByRole("button",{name:kind+"文字环绕",exact:true});
    await expect(action).toBeVisible();
    await expect(action.locator("..")).toContainText("对象居左，文字在右");
  }
  await rows.getByRole("button",{name:"形状文字环绕",exact:true}).click();
  await expect(page.locator("tr[data-target]")).toContainText("document/shape-gallery.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","跨段移动");
  await expect(rows.getByRole("button",{name:"移动文本框",exact:true})).toBeVisible();
  await page.fill("#search","箭头总汇");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".shape-entry svg")).toHaveCount(54);
  await expect(rows.locator(".shape-entry").first()).toContainText("箭头总汇 · 1");
  await page.fill("#search","流程图 · 决策");
  await expect(rows.locator(".shape-entry svg")).toHaveCount(2);
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("2 / 363");
  await rows.getByRole("button",{name:"流程图 · 决策",exact:true}).first().click();
  await expect(page.locator("tr[data-target]")).toContainText("document/shape-gallery.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","搜索图示");
  await expect(rows.locator(".subtools summary")).toHaveCount(2);
  await rows.getByRole("button",{name:"搜索图示",exact:true}).first().click();
  await expect(page.locator("tr[data-target]")).toContainText("document/linked-diagrams.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","背景透明度百分比");
  await expect(rows).toHaveCount(1);
  await expect(rows.locator(".subtools summary")).toContainText("1 / 127");
  await rows.getByRole("button",{name:"背景透明度百分比",exact:true}).click();
  await expect(page.locator("#area")).toHaveValue("个性装扮");
  await expect(page.locator("tr[data-target]")).toContainText("document/appearance.spec.ts");
  await page.click("#ribbon");
  await page.fill("#search","显示页面水平和垂直标尺");
  await expect(rows.locator(".subtools summary")).toContainText("1 / 22");
  await page.fill("#search","草料二维码");
  await expect(rows).toHaveCount(2);
  await expect(rows.locator(".plugin-item button:enabled")).toHaveCount(32);
  await page.selectOption("#area","效率工具");
  await expect(rows.locator(".plugin-details")).toContainText("无动态码托管");
  await page.setViewportSize({width:390,height:844});
  expect(await page.evaluate(()=>document.body.scrollWidth)).toBe(390);
  const [pluginCsv]=await Promise.all([page.waitForEvent("download"),page.click("#export")]);
  const plugins=await readFile(await pluginCsv.path(),"utf8");
  expect(plugins).toContain("草料二维码 → 二维码");
  expect(plugins).toContain("document/plugins.spec.ts#L");
  await rows.getByRole("button",{name:"二维码",exact:true}).click();
  await expect(page.locator("tr[data-target]")).toContainText("二维码");
  await expect(page.locator("#area")).toHaveValue("效率工具 · 插件");
  await page.setViewportSize({width:1440,height:960});
  await page.click("#ribbon");
  await page.selectOption("#area","插入");
  const cloudRow = rows.filter({ hasText: "微云文件" });
  await expect(cloudRow).toContainText("未接入腾讯微云授权选取");
  await expect(cloudRow.locator("button.related")).toHaveText("云文件");
  await page.selectOption("#area","会员专享");
  await expect(rows).toHaveCount(11);
  await expect(rows.locator("button.related")).toHaveCount(10);
  await page.fill("#search","PDF转换");
  await expect(rows).toHaveCount(1);
  await page.setViewportSize({width:390,height:844});
  expect(await page.evaluate(()=>document.body.scrollWidth)).toBe(390);
  const [matchCsv]=await Promise.all([page.waitForEvent("download"),page.click("#export")]);
  const detail=await readFile(await matchCsv.path(),"utf8");
  expect(detail).toContain("转换与图片");
  expect(detail).toContain("toolbar-workspace-office.spec.ts#L");
  await rows.locator("button.related").click();
  await expect(page.locator("tr[data-target]")).toContainText("PDF转换");
  await expect(page.locator("#area")).toHaveValue("转换与图片");
  expect(errors).toEqual([]);
  console.log("操作栏离线报告通过，控件记录 " + total + " 条，待补证 " + pending + " 条");
} finally {
  await browser.close();
}
