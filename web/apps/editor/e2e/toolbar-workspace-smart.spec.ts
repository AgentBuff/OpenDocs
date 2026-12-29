import { expect, test, type Locator, type Page } from "@playwright/test";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";
import { test as book } from "./spreadsheet/ribbon-fixture.js";
import { mediaPng } from "./support/mediaFixture.js";
import { randomUUID } from "node:crypto";
import { pivotFixture } from "./support/pivotFixture.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const desk = (page: Page) => page.getByRole("dialog", { name: "智能表", exact: true });
const edit = (page: Page) => page.getByRole("dialog", { name: "智能表编辑", exact: true });
const btn = (l: Page | Locator, name: string) => l.getByRole("button", { name, exact: true });
const mark = (name: string, ...labels: string[]) =>
  labels.forEach((l) => checkedControl("表格", "智能表 · " + name, l));
async function create(page: Page) {
  await page.goto("/");
  await btn(page, "新建文件").click();
  const creating = page.waitForResponse(
    (r) => r.request().method() === "POST" && r.url().endsWith("/api/artifacts"),
  );
  await page.getByRole("menuitem", { name: /智能表/ }).click();
  return (await (await creating).json()).id as string;
}
async function save(page: Page, name = "保存") {
  const sent = page.waitForResponse((r) => r.url().endsWith("/transactions") && r.request().method() === "POST");
  await btn(edit(page), name).click();
  expect((await sent).ok()).toBeTruthy();
  await expect(edit(page)).toHaveCount(0);
  await expect(btn(desk(page), "返回工作表")).toBeEnabled();
}
async function view(page: Page, name: string) {
  await btn(desk(page), "新建视图").click();
  await btn(desk(page), name + "视图").click();
  await save(page);
  await expect(btn(desk(page), name === "表格" ? "表格2" : name)).toHaveAttribute("aria-pressed", "true");
  mark("新建视图", name + "视图");
}
test("工作台智能表，六种视图联动、单选列约束、筛选排序、汇总和重新打开", async ({ page, request }, info) => {
  test.setTimeout(100000);
  const id = await create(page),
    d = desk(page),
    editor = edit(page);
  try {
    await expect(d).toBeVisible();
    await expect(d.locator("th")).toHaveCount(8);
    checkedControl("工作台", "在线文档", "智能表");
    for (const [name, state, start, end, hours] of [
      ["选题讨论", "已完成", "2026-06-01", "2026-06-02", "4"],
      ["录制课程", "进行中", "2026-06-03", "2026-06-08", "12"],
      ["整理反馈", "待开始", "2026-06-08", "2026-06-12", "6"],
    ]) {
      await btn(d, "＋ 新增记录").click();
      await editor.getByLabel("事项").fill(name);
      await editor.getByLabel("状态").selectOption(state);
      await editor.getByLabel("开始日期").fill(start);
      await editor.getByLabel("截止日期").fill(end);
      await editor.getByLabel("负责人").fill("林晓");
      await editor.getByLabel("工时").fill(hours);
      await save(page);
      await expect(d.locator("tbody")).toContainText(name);
    }
    mark("工具栏", "＋ 新增记录");
    mark("新增记录", "事项", "状态", "负责人", "开始日期", "截止日期", "工时", "保存");
    for (const name of ["事项", "负责人", "开始日期", "截止日期", "工时"]) {
      await btn(d, "设置列类型 " + name).click();
      await expect(editor.getByLabel("列名")).toHaveValue(name);
      await btn(editor, "取消").click();
      mark("列", "设置列类型 " + name);
    }
    await btn(d, "表格公告").click();
    await editor.getByLabel("公告内容").fill("每周五更新课程进度");
    await save(page);
    await expect(d.locator("aside")).toHaveText("每周五更新课程进度");
    mark("工具栏", "表格公告");
    mark("公告", "公告内容");
    await view(page, "看板");
    await btn(d, "视图设置").click();
    await editor.getByLabel("视图名称").fill("课程看板");
    await editor.getByLabel("分组依据").selectOption("2");
    await save(page);
    await expect(btn(d, "课程看板")).toHaveAttribute("aria-pressed", "true");
    await expect(d.locator(".st-board section")).toHaveCount(1);
    await btn(d, "视图设置").click();
    await editor.getByLabel("分组依据").selectOption("1");
    await save(page);
    mark("视图设置", "视图名称", "分组依据");
    const lane = (s: string) => d.locator(".st-board section").filter({ hasText: s });
    await expect(lane("待开始")).toContainText("整理反馈");
    await page.screenshot({ path: info.outputPath("board.png") });
    await lane("待开始").locator(".st-card").dragTo(lane("进行中"));
    await expect(lane("进行中").locator(".st-card")).toHaveCount(2);
    await view(page, "甘特");
    await btn(d, "视图设置").click();
    await editor.getByLabel("日期字段").selectOption("4");
    await editor.getByLabel("结束字段").selectOption("4");
    await save(page);
    await expect(d.locator(".st-gantt")).toContainText("2026-06-02 — 2026-06-12");
    await btn(d, "视图设置").click();
    await editor.getByLabel("日期字段").selectOption("3");
    await save(page);
    mark("甘特设置", "日期字段", "结束字段");
    await expect(d.locator(".st-gantt i")).toHaveCount(3);
    await expect(d.locator(".st-gantt")).toContainText("2026-06-01 — 2026-06-12");
    await page.screenshot({ path: info.outputPath("gantt.png") });
    await view(page, "日历");
    await expect(d.locator(".st-month")).toContainText("整理反馈");
    await btn(d, "下月").click();
    await expect(d.locator(".st-month")).not.toContainText("整理反馈");
    await btn(d, "上月").click();
    await btn(d, "整理反馈").click();
    mark("日历", "上月", "下月");
    await expect(editor.getByLabel("状态")).toHaveValue("进行中");
    await editor.getByLabel("事项").fill("回访学员");
    await save(page);
    await expect(d.locator(".st-month")).toContainText("回访学员");
    await page.screenshot({ path: info.outputPath("calendar.png") });
    await view(page, "画册");
    await expect(d.locator(".st-card")).toHaveCount(3);
    await expect(d.locator(".st-gallery")).toContainText("回访学员");
    await btn(d, "视图设置").click();
    await editor.getByLabel("排序列").selectOption("5");
    await editor.getByLabel("顺序").selectOption("desc");
    await editor.getByLabel("筛选列").selectOption("1");
    await editor.getByLabel("筛选值").selectOption("进行中");
    await save(page);
    await expect(d.locator(".st-card")).toHaveCount(2);
    await expect(d.locator(".st-card").first()).toContainText("录制课程");
    await btn(d, "数据统计").click();
    await expect(d.locator(".st-summary")).toContainText("合计 18 · 平均 9");
    await btn(d, "返回视图").click();
    mark("视图设置", "排序列", "顺序", "筛选列", "筛选值");
    await d.getByLabel("搜索记录").fill("回访");
    await expect(d.locator(".st-card")).toHaveCount(1);
    mark("工具栏", "视图设置", "数据统计", "搜索记录", "新建视图");
    await view(page, "表单");
    await btn(d, "开启新增提醒").click();
    await expect(btn(d, "管理新增提醒")).toBeEnabled();
    await btn(d, "管理新增提醒").click();
    await expect(d.locator(".st-rule")).toContainText("新增记录 → 文件所有者");
    await btn(d, "表单").click();
    await d.getByLabel("事项").fill("发布视频");
    await d.getByLabel("状态").selectOption("待开始");
    await btn(d, "提交记录").click();
    await expect(d).toContainText("已提交到智能表");
    await btn(d, "表格").click();
    await expect(d.locator("tbody tr")).toHaveCount(4);
    await expect(d.locator("tbody")).toContainText("发布视频");
    await expect
      .poll(async () => {
        const inbox = await (await request.get(root + "/notifications?limit=50")).json();
        return inbox.items.filter(
          (n: { artifactId: string; event: string }) => n.artifactId === id && n.event === "smartCreated",
        );
      })
      .toMatchObject([{ preview: "新增记录提醒 · 1 条记录" }]);
    mark("表单", "提交记录", "开启新增提醒", "管理新增提醒");
    await btn(d, "设置列类型 状态").click();
    await editor.getByLabel("选项").fill("待开始\n进行中");
    await btn(editor, "保存").click();
    await expect(editor.getByRole("alert")).toContainText("无法转换");
    await editor.getByLabel("选项").fill("待开始\n进行中\n已完成\n归档");
    await save(page);
    await btn(d, "打开记录 4").click();
    await editor.getByLabel("状态").selectOption("归档");
    await save(page);
    await expect(d.locator("tbody")).toContainText("归档");
    await btn(d, "＋ 添加列").click();
    await editor.getByLabel("列名").fill("公开");
    await editor.getByLabel("列类型").selectOption("checkbox");
    await save(page);
    await btn(d, "打开记录 4").click();
    await editor.getByLabel("公开").check();
    await save(page);
    await view(page, "表格");
    await btn(d, "视图设置").click();
    await btn(editor, "删除视图").click();
    await save(page, "确认删除");
    await expect(btn(d, "表格2")).toHaveCount(0);
    await page.reload();
    await expect(d.locator("tbody tr")).toHaveCount(4);
    await expect(d.locator("tbody")).toContainText("☑ 是");
    await expect(d.locator("aside")).toContainText("每周五");
    await expect(d.locator("nav button")).toHaveCount(7);
    await page.screenshot({ path: info.outputPath("grid.png") });
    await btn(d, "画册").click();
    await expect(d.locator(".st-card")).toHaveCount(2);
    await btn(d, "返回工作表").click();
    await expect(page.locator('[data-cell="4:0"]')).toContainText("发布视频");
    await btn(page, "打开智能表").click();
    await expect(d.locator("tbody")).toContainText("回访学员");
    mark("工具栏", "返回工作表");
    mark("视图", "表格");
    mark("列", "设置列类型 状态", "＋ 添加列");
    mark("列设置", "列名", "列类型", "选项");
    mark("删除视图", "删除视图");
    mark("删除视图确认", "确认删除");
    mark("工作表", "打开智能表");
    await btn(d, "＋ 新增记录").click();
    await btn(editor, "取消").click();
    await expect(d.locator("tbody tr")).toHaveCount(4);
    mark("新增记录", "取消");
  } finally {
    await request.delete(root + "/" + id);
  }
});

book("从选区、整表或底部新建，保留公式原件并验证撤销、复制和改列", async ({ page, sheet, request }) => {
  book.setTimeout(90000);
  const d = desk(page),
    form = edit(page);
  await sheet.write("项目", 1, 1);
  await sheet.write("预算", 1, 2);
  await sheet.write("活动布置", 2, 1);
  await sheet.write("=2*15", 2, 2);
  await sheet.write("不在选区", 3, 1);
  const snapshot = async () => (await (await request.get(root + "/" + sheet.id + "/snapshot")).json()).artifact;
  const original = await snapshot();
  await sheet.select(1, 1, 2, 2);
  await sheet.cell(2, 2).click({ button: "right" });
  await page.getByRole("menuitem", { name: "用所选数据新建智能表" }).click();
  await expect(d.locator("tbody tr")).toHaveCount(1);
  await expect(d.locator("tbody")).toContainText("活动布置");
  await expect(d.locator("tbody")).toContainText("30");
  await expect(btn(d, "设置列类型 预算")).toContainText("数字");
  // The grid renders optimistically. Verify the exact committed revision.
  await expect.poll(async () => (await snapshot()).revision).toBe(original.revision + 1);
  const converted = await snapshot();
  expect(converted.revision).toBe(original.revision + 1);
  expect(converted.payload.data.sheets[0]).toEqual(original.payload.data.sheets[0]);
  checkedControl("表格", "单元格右键菜单", "用所选数据新建智能表");
  await btn(d, "设置列类型 预算").click({ button: "right" });
  await form.getByLabel("列类型").selectOption("text");
  await form.getByLabel("列名").fill("预算说明");
  await save(page);
  await expect(btn(d, "设置列类型 预算说明")).toContainText("文本");
  await btn(d, "返回工作表").click();
  const menu = async (i: number, item: string) => {
    await page.locator(".ss__sheet-tab").nth(i).click({ button: "right" });
    await page.getByRole("menuitem", { name: item, exact: true }).click();
  };
  await menu(1, "复制工作表");
  await expect(d.locator("tbody")).toContainText("活动布置");
  await expect(btn(d, "设置列类型 预算说明")).toContainText("文本");
  await btn(d, "返回工作表").click();
  await menu(0, "生成智能表");
  await expect(d.locator("tbody tr")).toHaveCount(2);
  await expect(d.locator("tbody")).toContainText("不在选区");
  mark("工作表菜单", "生成智能表");
  await btn(d, "返回工作表").click();
  await btn(page, "新建智能表").click();
  await expect(d.locator("tbody tr")).toHaveCount(0);
  await expect(d.locator("th")).toHaveCount(8);
  await btn(d, "返回工作表").click();
  await expect(page.locator(".ss__sheet-tab")).toHaveCount(5);
  await page.getByTitle("撤销", { exact: true }).click();
  await expect(page.locator(".ss__sheet-tab")).toHaveCount(4);
  expect((await snapshot()).payload.data.sheets[0]).toEqual(original.payload.data.sheets[0]);
  mark("工作表", "新建智能表");
});

test("图片列、画册和记录删除，窄屏查看者保留水印，隐藏区域移除视图定义", async ({
  page,
  browser,
  request,
}, info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要本地身份");
  test.setTimeout(75000);
  const id = await create(page),
    d = desk(page),
    form = edit(page),
    url = root + "/" + id;
  const headers = { "x-oo-user": "reader" };
  const peer = await browser.newPage({ extraHTTPHeaders: headers, viewport: { width: 390, height: 844 } });
  try {
    await btn(d, "＋ 添加列").click();
    await form.getByLabel("列名").fill("封面");
    await form.getByLabel("列类型").selectOption("image");
    await save(page);
    await btn(d, "＋ 新增记录").click();
    await form.getByLabel("事项").fill("活动手册");
    await form.getByLabel("封面").setInputFiles({ name: "cover.png", mimeType: "image/png", buffer: mediaPng });
    await expect(form.getByRole("img")).toBeVisible();
    await save(page);
    await view(page, "画册");
    await expect(d.locator(".st-gallery img")).toHaveJSProperty("naturalWidth", 120);
    expect((await request.put(url + "/collaborators/reader", { data: { role: "viewer" } })).ok()).toBeTruthy();
    const security = await (await request.get(url + "/security")).json();
    expect(
      (
        await request.put(url + "/security", {
          data: { ...security, watermark: true, allowCopy: false, caption: "仅限内部" },
        })
      ).ok(),
    ).toBeTruthy();
    await peer.goto("/?doc=" + id + "&shared=1");
    const reader = desk(peer);
    await expect(reader).toBeVisible();
    await expect(btn(reader, "＋ 新增记录")).toHaveCount(0);
    await expect(btn(reader, "视图设置")).toHaveCount(0);
    await expect(reader.locator("[data-smart-cell]")).toHaveCount(0);
    await reader.locator("tbody td").nth(1).click();
    await expect(edit(peer).getByLabel("事项")).toBeDisabled();
    await expect(reader.getByRole("dialog", {name:"智能表单元格"})).toHaveCount(0);
    await btn(edit(peer), "取消").click();
    await btn(reader, "画册").click();
    await expect(reader.locator(".space-watermark span").first()).toContainText("仅限内部");
    await expect(reader.locator(".st-gallery img")).toHaveJSProperty("naturalWidth", 120);
    expect(await reader.evaluate((e) => e.scrollWidth <= e.clientWidth)).toBe(true);
    await peer.screenshot({ path: info.outputPath("reader.png") });
    await reader.locator(".st-card").click();
    await expect(edit(peer).getByLabel("事项")).toBeDisabled();
    await expect(edit(peer).locator(".space-watermark span").first()).toContainText("reader");
    await expect(btn(edit(peer), "保存")).toHaveCount(0);
    await peer.close();
    const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
    const { revision, payload } = await snap(),
      sheetId = payload.data.sheets[0].id;
    const transactionId = randomUUID();
    const bad = await request.post(url + "/transactions", {
      headers: { "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1,
        transactionId,
        intentId: randomUUID(),
        actorId: "smart",
        artifactId: id,
        baseRevision: revision,
        origin: "local",
        commands: [
          {
            commandId: randomUUID(),
            typeId: "spreadsheet.setCell",
            payload: { type: "setCell", sheetId, row: 1, column: 5, value: "无效数字" },
          },
        ],
      },
    });
    expect(bad.status()).toBeGreaterThanOrEqual(400);
    expect(bad.status()).toBeLessThan(500);
    expect((await snap()).revision).toBe(revision);
    const data = {
      expectedVersion: 0,
      expectedRevision: revision,
      rules: [
        {
          sheetId,
          defaultAccess: "hidden",
          members: {},
          range: { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 },
        },
      ],
    };
    expect((await request.put(url + "/spreadsheet-protections", { data })).ok()).toBeTruthy();
    const masked = await (await request.get(url + "/snapshot", { headers })).text();
    expect(masked).not.toContain("活动手册");
    expect(masked).not.toContain("smartTable");
    expect(masked).toContain("封面");
    await d.locator(".st-card").click();
    await btn(form, "删除记录").click();
    await save(page, "确认删除");
    await expect(d.locator(".st-card")).toHaveCount(0);
    mark("删除记录", "删除记录");
    mark("删除记录确认", "确认删除");
    await page.reload();
    await expect(d.locator("tbody tr")).toHaveCount(0);
  } finally {
    await peer.close();
    await request.delete(url);
  }
});

test("透视表右键以当前结果生成智能表，保持原始数据和透视表定义", async ({ page, request }) => {
  const { snapshot, remove } = await pivotFixture(request, page);
  try {
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    await btn(page.getByRole("toolbar", { name: "插入" }), "透视表").click();
    const panel = page.getByRole("dialog", { name: "数据透视表" });
    await expect(panel.locator("tr").last()).toHaveText("总计300200500");
    await panel.getByText("生成到新工作表").click();
    await expect.poll(snapshot).toMatchObject({ revision: 3, sheets: [{}, { name: "数据透视表" }] });
    const before = await snapshot();
    const cell = (key: string) => page.locator('[data-cell="' + key + '"]');
    await expect(cell("3:3")).toHaveText("500");
    await cell("0:0").click();
    await cell("3:3").click({ modifiers: ["Shift"] });
    await cell("1:1").click({ button: "right" });
    await expect(page.getByRole("menuitem", { name: "编辑或刷新透视表" })).toBeVisible();
    await page.getByRole("menuitem", { name: "用所选数据新建智能表" }).click();
    await expect(desk(page).locator("tbody tr")).toHaveCount(3);
    await expect(desk(page).locator("tbody tr").last()).toContainText("500");
    // The local projection may render before the server acknowledges the new sheet.
    await expect
      .poll(snapshot)
      .toMatchObject({ revision: 4, sheets: [{}, {}, { metadata: { smartTable: { version: 1 } } }] });
    const after = await snapshot();
    expect(after.sheets.slice(0, 2)).toEqual(before.sheets);
    expect(after.sheets[2].metadata.smartTable?.fields).toHaveLength(4);
    expect(after.sheets[2].cells.find((c) => c.row === 3 && c.column === 3)?.value).toBe(500);
    checkedControl("表格", "透视表右键", "用所选数据新建智能表");
  } finally {
    await remove();
  }
});

const quick = (page: Page) => page.getByRole("dialog", { name: "智能表单元格", exact: true });
const smartCell = (page: Page, row: number, column: number) =>
  desk(page).locator('[data-smart-cell="' + row + ":" + column + '"]');
async function pasteSmart(cell: Locator, text: string) {
  await cell.evaluate((el, value) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", value);
    el.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData }));
  }, text);
}

test("智能表逐格录入、移格、取消、列类型校验和只清除目标格", async ({ page, request }, info) => {
  const id = await create(page), d = desk(page), form = quick(page);
  const url = root + "/" + id;
  const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const cell = (i: number) => smartCell(page, 1, i);
  try {
    await cell(0).click();
    const before = await snap();
    await form.getByLabel("事项").fill("不保存");
    await btn(form, "取消编辑").click();
    await expect(d.locator("tbody tr")).toHaveCount(0);
    expect((await snap()).revision).toBe(before.revision);
    await cell(0).click();
    await form.getByLabel("事项").fill("发版清单");
    await page.keyboard.press("Tab");
    await expect(cell(1)).toBeFocused();
    await page.keyboard.press("F2");
    await form.getByLabel("状态").selectOption("进行中");
    await btn(form, "保存单元格").click();
    await expect(cell(1)).toContainText("进行中");
    await expect(cell(1)).toBeFocused();
    await page.keyboard.press("ArrowRight");
    await expect(cell(2)).toBeFocused();
    await page.keyboard.press("Enter");
    await form.getByLabel("负责人").fill("姜月");
    await page.keyboard.press("Tab");
    await expect(cell(3)).toBeFocused();
    for (const [i, name, day] of [[3, "开始日期", "2028-02-28"], [4, "截止日期", "2028-02-29"]] as const) {
      await cell(i).click();
      await form.getByLabel(name).fill(day);
      await expect(form.getByLabel(name)).toHaveValue(day);
      await btn(form, "保存单元格").click();
      await expect(cell(i)).toContainText(day);
    }
    await cell(5).click();
    await form.getByLabel("工时").fill("待定");
    await btn(form, "保存单元格").click();
    await expect(form.getByRole("alert")).toContainText("数字");
    await expect.poll(async () => (await snap()).revision).toBe(before.revision + 5);
    await form.getByLabel("工时").fill("2.5");
    await info.attach("smart-cell.png", { body: await page.screenshot(), contentType: "image/png" });
    await page.keyboard.press("Shift+Tab");
    await expect(cell(4)).toBeFocused();
    await page.keyboard.press("Delete");
    await btn(form, "保存单元格").click();
    await expect(cell(4)).toHaveText("—");
    await cell(0).click();
    await form.getByLabel("事项").fill("不要改");
    await page.keyboard.press("Escape");
    await expect(form).toHaveCount(0);
    await expect(d).toBeVisible();
    await page.reload();
    await expect(cell(0)).toHaveText("发版清单");
    await expect(cell(5)).toHaveText("2.5");
    await btn(d, "打开记录 1").click();
    await expect(edit(page).getByLabel("开始日期")).toHaveValue("2028-02-28");
    await expect(edit(page).getByLabel("截止日期")).toHaveValue("");
    await btn(edit(page), "取消").click();
    const after = await snap();
    expect(after.revision).toBe(before.revision + 7);
    expect(after.payload.data.sheets[0].cells).toEqual(expect.arrayContaining([
      expect.objectContaining({ row: 1, column: 5, value: 2.5 }),
      expect.objectContaining({ row: 1, column: 2, value: "姜月" }),
    ]));
    mark("单元格", "事项", "状态", "负责人", "开始日期", "截止日期", "工时", "保存单元格", "取消编辑");
    for (const [name, kind] of [["复核", "checkbox"], ["附件", "image"]]) {
      await btn(d, "＋ 添加列").click();
      await edit(page).getByLabel("列名").fill(name);
      await edit(page).getByLabel("列类型").selectOption(kind);
      await save(page);
    }
    await cell(6).click();
    await form.getByLabel("复核").check();
    await btn(form, "保存单元格").click();
    await expect(cell(6)).toContainText("☑ 是");
    await cell(7).click();
    await form.getByLabel("附件").setInputFiles({ name: "cover.png", mimeType: "image/png", buffer: mediaPng });
    await expect(form.getByRole("img")).toBeVisible();
    await btn(form, "保存单元格").click();
    await expect(cell(7).locator("img")).toHaveJSProperty("naturalWidth", 120);
    await cell(7).click();
    await btn(form, "移除图片").click();
    await btn(form, "保存单元格").click();
    await expect(cell(7)).toHaveText("—");
    mark("单元格", "复核", "附件", "移除图片");
  } finally { await request.delete(url); }
});

test("智能表多格粘贴按分组、排序和筛选后顺序写入，整批校验与撤销", async ({ page, request }, info) => {
  const id = await create(page), d = desk(page), form = quick(page);
  const url = root + "/" + id;
  const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const cell = (row: number, col: number) => smartCell(page, row, col);
  const confirm = btn(form, "确认粘贴");
  const input = form.getByLabel("粘贴内容");
  try {
    await cell(1, 0).click();
    const before = await snap();
    await btn(form, "粘贴多格").click();
    await input.fill("甲\t进行中\n乙\t不存在");
    await expect(form.getByRole("alert")).toContainText("第 2 行");
    await expect(confirm).toBeDisabled();
    await confirm.evaluate(el => (el as HTMLButtonElement).click());
    expect((await snap()).revision).toBe(before.revision);
    await btn(form, "取消编辑").click();
    await expect(d.locator("tbody tr")).toHaveCount(0);
    await pasteSmart(cell(1, 0), [
      "发布视频\t进行中\t甲\t2028-03-01\t2028-03-02\t2",
      "内部复核\t已完成\t乙\t2028-03-02\t2028-03-03\t5",
      "制作封面\t进行中\t丙\t2028-02-28\t2028-02-29\t8",
    ].join("\r\n"));
    await expect(form).toContainText("3 行 × 6 列 · 新增 3 条");
    await info.attach("smart-paste.png", { body: await page.screenshot(), contentType: "image/png" });
    await confirm.click();
    await expect(form).toHaveCount(0);
    await expect(d.locator("tbody tr")).toHaveCount(3);
    await expect.poll(async () => (await snap()).revision).toBe(before.revision + 1);
    await btn(d, "视图设置").click();
    await edit(page).getByLabel("分组依据").selectOption("1");
    await edit(page).getByLabel("排序列").selectOption("5");
    await edit(page).getByLabel("顺序").selectOption("desc");
    await edit(page).getByLabel("筛选列").selectOption("1");
    await edit(page).getByLabel("筛选值").selectOption("进行中");
    await save(page);
    await expect(d.locator("tbody tr")).toHaveCount(2);
    await expect(d.locator("tbody tr").first()).toContainText("制作封面");
    await expect(cell(4, 0)).toHaveCount(0);
    await pasteSmart(cell(3, 2), "第一行\n第二行\n第三行");
    await expect(form.getByRole("alert")).toContainText("超出当前显示");
    await expect(confirm).toBeDisabled();
    await input.fill("新负责人\n0012");
    await expect(form.locator("tbody tr td:first-child")).toHaveText(["3", "1"]);
    const grouped = await snap();
    await confirm.click();
    await expect(form).toHaveCount(0);
    await expect(cell(3, 2)).toHaveText("新负责人");
    await expect(cell(1, 2)).toHaveText("0012");
    await expect.poll(async () => (await snap()).revision).toBe(grouped.revision + 1);
    const updated = await snap();
    expect(updated.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({ row: 2, column: 2, value: "乙" }));
    await info.attach("smart-grid.png", { body: await page.screenshot(), contentType: "image/png" });
    await btn(d, "返回工作表").click();
    await page.getByTitle("撤销", { exact: true }).click();
    await expect.poll(async () => (await snap()).payload.data.sheets[0].cells).toEqual(grouped.payload.data.sheets[0].cells);
    await page.reload();
    await expect(cell(3, 2)).toHaveText("丙");
    await expect(cell(1, 2)).toHaveText("甲");
    mark("单元格","粘贴多格");
    mark("多格粘贴","粘贴内容","取消编辑","确认粘贴");
    checkedGuard("表格","智能表 · 多格粘贴","确认粘贴");
  } finally { await request.delete(url); }
});

test("智能表窄屏编辑期间协作者提交新值，旧草稿不可覆盖", async ({ page, browser, request }, info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要本地身份");
  const id = await create(page), url = root + "/" + id;
  const peerId = "smart-" + randomUUID().slice(0, 8);
  const peer = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": peerId } });
  const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  try {
    await page.setViewportSize({ width: 390, height: 740 });
    await smartCell(page, 1, 0).click();
    await quick(page).getByLabel("事项").fill("初稿");
    await page.keyboard.press("Enter");
    await expect(smartCell(page, 2, 0)).toBeFocused();
    await expect(btn(desk(page), "返回工作表")).toBeEnabled();
    expect((await request.put(url + "/collaborators/" + peerId, { data: { role: "editor" } })).ok()).toBeTruthy();
    await peer.goto("/?doc=" + id + "&shared=1");
    await expect(smartCell(peer, 1, 0)).toHaveText("初稿");
    await smartCell(page, 1, 0).click();
    await quick(page).getByLabel("事项").fill("未提交的修订");
    const original = await snap();
    await smartCell(peer, 1, 0).click();
    await quick(peer).getByLabel("事项").fill("协作者已修改");
    await btn(quick(peer), "保存单元格").click();
    await expect(quick(peer)).toHaveCount(0);
    await expect(quick(page).getByRole("alert")).toContainText("内容已更新");
    const submit = btn(quick(page), "保存单元格");
    await expect(submit).toBeDisabled();
    await submit.evaluate(el => (el as HTMLButtonElement).click());
    await expect(quick(page).getByLabel("事项")).toHaveValue("未提交的修订");
    expect(await quick(page).evaluate(el => el.scrollWidth <= el.clientWidth && el.getBoundingClientRect().right <= window.innerWidth)).toBe(true);
    await info.attach("smart-conflict.png", { body: await page.screenshot(), contentType: "image/png" });
    await btn(quick(page), "取消编辑").click();
    await expect(smartCell(page, 1, 0)).toHaveText("协作者已修改");
    expect((await snap()).revision).toBe(original.revision + 1);
    mark("单元格","保存单元格");
    checkedGuard("表格","智能表 · 单元格","保存单元格");
  } finally {
    await peer.close();
    await request.delete(url);
  }
});

test("智能表修改和清空内容后保留原链接与样式，重开仍可核对", async ({ page, request }) => {
  const id = await create(page), url = root + "/" + id;
  const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  try {
    await expect(btn(desk(page), "返回工作表")).toBeEnabled();
    const original = await snap();
    const sheetId = original.payload.data.sheets[0].id;
    const transactionId = randomUUID();
    const attrs = { hyperlink: "https://example.com/docs", linkTooltip: "查看说明" };
    const style = { fill: { foreground: "#DCFCE7" } };
    const result = await request.post(url + "/transactions", {
      headers: { "If-Match": '"' + original.revision + '"', "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1, transactionId, actorId: "smart-format", origin: "local", artifactId: id,
        baseRevision: original.revision, intentId: randomUUID(),
        commands: [
          { type: "setCell", sheetId, row: 1, column: 0, value: "合同", attrs: {} },
          { type: "setCell", sheetId, row: 1, column: 2, value: "旧说明", attrs },
          { type: "setCellStyle", sheetId, row: 1, column: 2, style },
        ].map(payload => ({ commandId: randomUUID(), typeId: "spreadsheet." + payload.type, payload })),
      },
    });
    expect(result.ok(), await result.text()).toBeTruthy();
    const savedCell = async () => (await snap()).payload.data.sheets[0].cells.find(
      (cell: { row:number; column:number }) => cell.row === 1 && cell.column === 2);
    await page.reload();
    const target = smartCell(page, 1, 2);
    await expect(target).toHaveText("旧说明");
    await target.click();
    await quick(page).getByLabel("负责人").fill("新说明");
    await btn(quick(page), "保存单元格").click();
    await expect.poll(savedCell).toMatchObject({ value: "新说明", attrs, style });
    await target.focus();
    await page.keyboard.press("Delete");
    await btn(quick(page), "保存单元格").click();
    await expect.poll(savedCell).toMatchObject({ attrs, style, value: null });
    await page.reload();
    await expect(target).toHaveText("—");
    await expect(smartCell(page, 1, 0)).toHaveText("合同");
    expect((await snap()).revision).toBe(original.revision + 3);
  } finally { await request.delete(url); }
});

test("智能表组合筛选、次要排序与子分组在重开后保留，多选支持精确筛选", async ({page, request}) => {
  const id = await create(page), d = desk(page), form = edit(page);
  try {
    await btn(d, "＋ 添加列").click();
    await form.getByLabel("列名").fill("类别");
    await form.getByLabel("列类型").selectOption("multiSelect");
    await form.getByLabel("选项").fill("课程\n课程包\n复核");
    await save(page);
    for (const [name, owner, tag, hours] of [
      ["课时一", "甲", "课程", "2"], ["课时二", "甲", "课程", "12"],
      ["课时三", "甲", "课程包", "16"], ["课时四", "乙", "课程", "8"],
    ]) {
      await btn(d, "＋ 新增记录").click();
      await form.getByLabel("事项").fill(name);
      await form.getByLabel("负责人").fill(owner);
      await form.getByLabel("状态").selectOption("进行中");
      await form.getByLabel("工时").fill(hours);
      await form.getByRole("checkbox", { name: tag, exact: true }).check();
      await form.getByRole("checkbox", { name: "复核" }).check();
      await save(page);
    }
    await btn(d, "视图设置").click();
    const select = (name: string, value: string) => form.getByLabel(name, {exact: true}).selectOption(value);
    await select("分组依据", "1");
    await btn(form, "添加子分组").click();
    await select("分组列 2", "2");
    await select("排序列", "2");
    await btn(form, "添加次要排序").click();
    await select("排序列 2", "5");
    await select("顺序 2", "desc");
    await select("筛选列", "6");
    await select("筛选值", "课程");
    await btn(form, "添加筛选条件").click();
    await select("筛选列 2", "2");
    await form.getByLabel("筛选值 2").fill("甲");
    await save(page);
    const check = async () => {
      const rows = d.locator("tbody tr");
      await expect(rows).toHaveCount(2);
      await expect(rows.first()).toContainText("课时二");
      await expect(rows.last()).toContainText("课时一");
      await expect(d.locator("h3").filter({hasText:"进行中 / 甲"})).toContainText("2");
    };
    await check();
    await page.reload();
    await check();
    await btn(d, "视图设置").click();
    await btn(form, "移除筛选 2").click();
    await btn(form, "移除排序 2").click();
    await btn(form, "移除分组 2").click();
    await save(page);
    await expect(d.locator("tbody tr")).toHaveCount(3);
    mark("视图设置","添加子分组","添加次要排序","添加筛选条件","分组列 2","排序列 2","顺序 2","筛选列 2","筛选值 2","移除筛选 2","移除排序 2","移除分组 2");
  } finally { await request.delete(root + "/" + id); }
});

test("记录回收站通过历史权限读取，原位置被占用时追加，恢复后刷新不重复", async ({page, request}) => {
  const id = await create(page), d = desk(page), form = edit(page);
  const url = root + "/" + id;
  try {
    const add = async (name: string) => {
      await btn(d, "＋ 新增记录").click();
      await form.getByLabel("事项").fill(name);
      await form.getByLabel("工时").fill("0");
      await save(page);
    };
    await add("原来的记录");
    await btn(d, "打开记录 1").click();
    await btn(form, "删除记录").click();
    await save(page, "确认删除");
    const snapshot = await (await request.get(url + "/snapshot")).json();
    expect(JSON.stringify(snapshot.artifact.payload)).not.toContain("原来的记录");
    await add("后来新增");
    await page.reload();
    await btn(d, "记录回收站").click();
    await page.route("**/revisions/*", route => route.fulfill({status:403, body:"{}"}), {times:1});
    await btn(d, "查看并恢复").click();
    await expect(d.getByRole("alert")).toContainText("无法访问此历史版本");
    await expect(form).toHaveCount(0);
    await btn(d, "查看并恢复").click();
    await expect(form.getByLabel("事项")).toHaveValue("原来的记录");
    await expect(form.getByLabel("工时")).toHaveValue("0");
    await save(page, "确认恢复");
    await page.reload();
    await expect(d.locator("tbody tr")).toHaveCount(2);
    await expect(d.locator("tbody tr").first()).toContainText("后来新增");
    await expect(d.locator("tbody tr").last()).toContainText("原来的记录");
    await btn(d, "记录回收站").click();
    await expect(d).toContainText("暂无已删除的记录");
    await btn(d, "关闭回收站").click();
    mark("工具栏","记录回收站","关闭回收站");
    mark("记录回收站","查看并恢复","确认恢复");
  } finally { await request.delete(url); }
});

test("智能表看板跨三级分组拖动只提交一次，键盘移动保留数值类型和新建默认值", async ({page, request}) => {
  const id = await create(page), d = desk(page), form = edit(page);
  const url = root + "/" + id;
  const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const lane = (name: string) => d.getByRole("region", {name, exact: true});
  try {
    for (const [name,state,owner,hours] of [
      ["任务一","待开始","甲","2"],["任务二","进行中","乙","8"],["任务三","进行中","甲","0"],
    ]) {
      await btn(d,"＋ 新增记录").click();
      await form.getByLabel("事项").fill(name);
      await form.getByLabel("状态").selectOption(state);
      await form.getByLabel("负责人").fill(owner);
      await form.getByLabel("工时").fill(hours);
      await save(page);
    }
    await view(page,"看板");
    await btn(d,"视图设置").click();
    await form.getByLabel("分组依据", {exact:true}).selectOption("1");
    await btn(form,"添加子分组").click();
    await form.getByLabel("分组列 2",{exact:true}).selectOption("2");
    await btn(form,"添加子分组").click();
    await form.getByLabel("分组列 3",{exact:true}).selectOption("5");
    await save(page);
    const before = await snap();
    const target = lane("进行中 / 乙 / 8");
    await lane("待开始 / 甲 / 2").locator(".st-card").dragTo(target);
    await expect(target.locator(".st-card")).toHaveCount(2);
    await expect.poll(async () => (await snap()).revision).toBe(before.revision + 1);
    const moved = await snap();
    expect(moved.revision).toBe(before.revision + 1);
    expect(moved.payload.data.sheets[0].cells).toEqual(expect.arrayContaining([
      expect.objectContaining({row:1,column:1,value:"进行中"}),
      expect.objectContaining({row:1,column:2,value:"乙"}),
      expect.objectContaining({row:1,column:5,value:8}),
    ]));
    await btn(target,"＋ 添加记录").click();
    await expect(form.getByLabel("负责人")).toHaveValue("乙");
    await expect(form.getByLabel("工时")).toHaveValue("8");
    await btn(form,"取消").click();
    await page.reload();
    if (!await target.isVisible()) await btn(d,"看板").click();
    await expect(target.locator(".st-card")).toHaveCount(2);
    await target.locator(".st-card").filter({hasText:"任务一"}).press("Alt+ArrowRight");
    await expect(lane("进行中 / 甲 / 0").locator(".st-card")).toHaveCount(2);
    await expect.poll(async () => (await snap()).revision).toBe(before.revision + 2);
    const keyed = await snap();
    expect(keyed.revision).toBe(before.revision + 2);
    expect(keyed.payload.data.sheets[0].cells).toContainEqual(expect.objectContaining({row:1,column:5,value:0}));
  } finally { await request.delete(url); }
});
