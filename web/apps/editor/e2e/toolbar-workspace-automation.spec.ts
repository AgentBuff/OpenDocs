import { actorHeaders, actorSession, fixtureMember } from "./support/officeIdentity.js";
import { expect, test, type Locator, type Page } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

import { randomUUID } from "node:crypto";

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
function actions(page: Page) {
  const d = desk(page);
  const click = (name: string) => btn(d, name).click();
  async function commit(name: string, scope: Locator = d) {
    const sent = page.waitForResponse((r) => r.url().endsWith("/transactions") && r.request().method() === "POST");
    await btn(scope, name).click();
    const response = await sent;
    expect(response.ok(), await response.text()).toBeTruthy();
    await expect(btn(d, "返回工作表")).toBeEnabled();
    await expect(d.locator("dialog")).toHaveCount(0);
    return response.request();
  }
  async function add(title: string, status: string, hours: string, date?: string) {
    await click("＋ 新增记录");
    await edit(page).getByLabel("事项").fill(title);
    await edit(page).getByLabel("状态").selectOption(status);
    await edit(page).getByLabel("工时").fill(hours);
    if (date) await edit(page).getByLabel("截止日期").fill(date);
    return commit("保存");
  }
  return { click, commit, add, d };
}
test("仪表盘 · 五类组件、条件联动、钻取、排序、持久化与只读权限", async ({ page, browser, request }, info) => {
  test.setTimeout(105000);
  const id = await create(page),
    url = root + "/" + id;
  const { d, click, commit, add } = actions(page);
  const charts = d.locator(".st-charts article");
  const dialog = d.getByRole("dialog", { name: "图表设置" });
  const reader = await browser.newPage({
    ...actorSession(actorHeaders("reader")),
    viewport: { width: 390, height: 844 },
  });
  try {
    await add("用户访谈", "已完成", "10");
    await add("视觉探索", "进行中", "12");
    await add("交互原型", "进行中", "4");
    await add("上线验收", "待开始", "6");
    await click("仪表盘");
    await click("添加图表");
    await click("取消");
    await expect(charts).toHaveCount(0);
    for (const [name, kind, mode] of [
      ["状态分布", "donut", "count"],
      ["投入总工时", "metric", "sum"],
      ["各阶段平均工时", "bar", "average"],
      ["各阶段投入", "column", "sum"],
      ["任务工时", "line", "sum"],
    ]) {
      await click("添加图表");
      await dialog.getByLabel("图表标题").fill(name);
      await dialog.getByLabel("图表类型").selectOption(kind);
      if (kind !== "metric") await dialog.getByLabel("分类字段").selectOption(kind === "line" ? "0" : "1");
      await dialog.getByLabel("汇总方式").selectOption(mode);
      if (mode !== "count") await dialog.getByLabel("数值字段").selectOption("5");
      await commit("保存图表");
      await expect(charts.last()).toContainText(name);
    }
    await expect(d.locator("output")).toHaveText("32");
    await expect(d.locator("svg[aria-label=环形图] path")).toHaveCount(3);
    await expect(d.locator("svg[aria-label=柱状图] rect")).toHaveCount(3);
    await expect(d.locator("svg[aria-label=折线图] circle")).toHaveCount(4);
    await expect(charts.nth(2).getByRole("button", { name: /进行中/ })).toContainText("8");
    await page.screenshot({ path: info.outputPath("dashboard.png") });
    await charts
      .first()
      .getByRole("button", { name: /进行中/ })
      .click();
    await expect(d.locator("output")).toHaveText("16");
    await click("查看明细");
    await expect(d.locator(".st-detail button")).toHaveCount(2);
    await d.locator(".st-detail button").first().click();
    await expect(edit(page).getByLabel("事项")).toHaveValue("视觉探索");
    await edit(page).getByLabel("工时").fill("14");
    await commit("保存");
    await expect(d.locator("output")).toHaveText("18");
    await click("清除联动筛选");
    await click("查看明细");
    await expect(d.locator("output")).toHaveText("34");
    await d.getByLabel("搜索记录").fill("验收");
    await expect(d.locator("output")).toHaveText("6");
    await expect(d.locator("svg[aria-label=环形图] path")).toHaveCount(1);
    await d.getByLabel("搜索记录").clear();
    await commit("后移图表", charts.first());
    await expect(charts.first()).toContainText("投入总工时");
    await commit("前移图表", charts.nth(1));
    await expect(charts.first()).toContainText("状态分布");
    await commit("全宽", charts.first());
    await expect(charts.first()).toHaveClass("st-wide");
    await commit("半宽", charts.first());
    await expect(charts.first()).not.toHaveClass("st-wide");
    await btn(charts.first(), "编辑图表").click();
    await dialog.getByLabel("图表标题").fill("项目进展");
    await commit("保存图表");
    await btn(charts.last(), "删除图表").click();
    await commit("确认删除图表");
    await page.reload();
    await click("仪表盘");
    await expect(charts).toHaveCount(4);
    await expect(charts.first()).toContainText("项目进展");
    await expect(d.locator("output")).toHaveText("34");
    mark("工具栏", "仪表盘");
    mark(
      "仪表盘",
      "添加图表",
      "查看明细",
      "清除联动筛选",
      "后移图表",
      "前移图表",
      "全宽",
      "半宽",
      "编辑图表",
      "删除图表",
    );
    mark(
      "图表设置",
      "图表标题",
      "图表类型",
      "分类字段",
      "汇总方式",
      "数值字段",
      "保存图表",
      "取消",
      "确认删除图表",
    );
    expect((await request.put(url + "/collaborators/reader", { data: { role: "viewer" } })).ok()).toBeTruthy();
    await reader.goto("/?doc=" + id + "&shared=1");
    await btn(desk(reader), "仪表盘").click();
    await expect(desk(reader).locator("output")).toHaveText("34");
    await expect(btn(desk(reader), "添加图表")).toHaveCount(0);
    await expect(btn(desk(reader), "自动化流程")).toHaveCount(0);
    expect(await desk(reader).evaluate((el) => el.scrollWidth <= el.clientWidth)).toBeTruthy();
    await reader.screenshot({ path: info.outputPath("mobile.png") });
  } finally {
    await reader.close();
    await request.delete(url);
  }
});

test("自动化 · 条件、修改字段、到期、幂等、权限撤销和通知跳转", async ({ page, browser, request }, info) => {
  test.setTimeout(105000);
  const id = await create(page),
    url = root + "/" + id;
  const { d, click, commit, add } = actions(page);
  const dialog = d.getByRole("dialog", { name: "流程设置" });
  const rules = d.locator(".st-rule");
  const user = await fixtureMember("peer-" + randomUUID().slice(0, 8));
  const headers = actorHeaders(user);
  const peer = await browser.newPage(actorSession(headers));
  const snap = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const inbox = async (who: Record<string, string> = {}) =>
    (
      (await (await request.get(root + "/notifications?limit=50", { headers: who })).json()).items as {
        event: string;
        artifactId: string;
        preview: string;
      }[]
    ).filter((n) => n.artifactId === id && n.event.startsWith("smart"));
  try {
    expect((await request.put(url + "/collaborators/" + user, { data: { role: "editor" } })).ok()).toBeTruthy();
    await click("自动化流程");
    await click("新建空白流程");
    await dialog.getByLabel("触发方式").selectOption("updated");
    await click("取消");
    await expect(rules).toHaveCount(0);
    await click("新建空白流程");
    await dialog.getByLabel("流程名称").fill("测试提醒");
    await dialog.getByLabel("触发方式").selectOption("updated");
    await commit("保存流程");
    await expect(rules.first()).toContainText("记录修改");
    await click("删除流程");
    await commit("确认删除流程");
    await expect(rules).toHaveCount(0);
    await click("新增记录提醒");
    await dialog.getByLabel("流程名称").fill("新任务");
    await dialog.getByLabel("筛选条件").selectOption("1");
    await dialog.getByLabel("等于").selectOption("进行中");
    await dialog.getByLabel("接收人").selectOption(user);
    await dialog.getByLabel("保存后启用").uncheck();
    await commit("保存流程");
    await expect(btn(rules.first(), "启用流程")).toBeVisible();
    await add("尚未启用", "进行中", "3");
    expect(await inbox(headers)).toHaveLength(0);
    await commit("启用流程");
    await click("记录修改提醒");
    await dialog.getByLabel("触发字段").selectOption("5");
    await commit("保存流程");
    await click("到期提醒");
    await dialog.getByLabel("触发字段").selectOption("4");
    await commit("保存流程");
    await btn(rules.nth(1), "编辑流程").click();
    await dialog.getByLabel("流程名称").fill("工时变更");
    await commit("保存流程");
    await expect(rules.nth(1)).toContainText("工时变更");
    await expect(rules).toHaveCount(3);
    await page.screenshot({ path: info.outputPath("flows.png") });
    await add("未满足条件", "待开始", "1");
    expect(await inbox(headers)).toHaveLength(0);
    const today = new Date(Date.now() + 8 * 3600000).toISOString();
    const tx = await add("联调", "进行中", "4", today.slice(0, 10));
    const replay = await request.post(url + "/transactions", {
      headers: { "If-Match": tx.headers()["if-match"], "x-transaction-id": tx.headers()["x-transaction-id"] },
      data: tx.postDataJSON(),
    });
    expect(replay.ok()).toBeTruthy();
    expect((await inbox(headers)).map((n) => n.event)).toEqual(["smartCreated"]);
    const due = today.slice(11, 13) >= "09" ? ["smartDue"] : [];
    expect((await inbox()).map((n) => n.event)).toEqual(due);
    await click("自动化流程");
    await click("打开记录 3");
    await edit(page).getByLabel("事项").fill("联调与验证");
    await commit("保存");
    expect((await inbox()).map((n) => n.event)).toEqual(due);
    await click("打开记录 3");
    await edit(page).getByLabel("工时").fill("9");
    await commit("保存");
    expect((await inbox()).map((n) => n.event)).toEqual(["smartUpdated", ...due]);
    await peer.goto("/");
    await btn(peer, "协作通知").click();
    const link = peer.getByRole("link", { name: /新增了智能表记录/ });
    await expect(link.locator("blockquote")).toHaveText("新任务 · 1 条记录");
    await expect(link).toHaveAttribute("href", /smartSheet=/);
    await link.click();
    await expect(desk(peer).locator("tbody")).toContainText("联调与验证");
    await expect(btn(desk(peer), "自动化流程")).toHaveCount(0);
    const { revision, payload } = await snap(),
      sheet = payload.data.sheets[0];
    const transactionId = randomUUID();
    sheet.metadata.smartTable.automations = [];
    const denied = await request.post(url + "/transactions", {
      headers: { ...headers, "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1,
        transactionId,
        intentId: randomUUID(),
        actorId: "grid",
        artifactId: id,
        baseRevision: revision,
        origin: "local",
        commands: [
          {
            commandId: randomUUID(),
            typeId: "spreadsheet.setSheetMetadata",
            payload: { type: "setSheetMetadata", sheetId: sheet.id, metadata: sheet.metadata },
          },
        ],
      },
    });
    expect(denied.status(), await denied.text()).toBe(403);
    expect((await snap()).revision).toBe(revision);
    await click("自动化流程");
    await commit("停用流程", rules.first());
    await add("已停用", "进行中", "1");
    expect(await inbox(headers)).toHaveLength(1);
    await commit("启用流程", rules.first());
    expect((await request.delete(url + "/collaborators/" + user)).ok()).toBeTruthy();
    await add("已撤销权限", "进行中", "1");
    expect(await inbox(headers)).toHaveLength(0);
    await btn(rules.first(), "删除流程").click();
    await commit("确认删除流程");
    await page.reload();
    await click("自动化流程");
    await expect(rules).toHaveCount(2);
    mark("工具栏", "自动化流程");
    mark(
      "自动化流程",
      "新建空白流程",
      "新增记录提醒",
      "记录修改提醒",
      "到期提醒",
      "启用流程",
      "停用流程",
      "编辑流程",
      "删除流程",
    );
    mark(
      "流程设置",
      "流程名称",
      "触发方式",
      "触发字段",
      "筛选条件",
      "等于",
      "接收人",
      "保存后启用",
      "保存流程",
      "取消",
      "确认删除流程",
    );
  } finally {
    await peer.close();
    await request.delete(url);
  }
});
