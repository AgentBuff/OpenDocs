import { actorHeaders, fixtureMember, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { readFile } from "node:fs/promises";
import { expect, test, type APIRequestContext, type Locator } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const mark = (...labels: string[]) => labels.forEach(label => checkedControl("工作台", "高级搜索", label));
const as = (user: string) => (actorHeaders(user));
async function create(request: APIRequestContext, kind: string, title: string) {
  const response = await request.post(root, { data: { kind, title } });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await response.json()).id as string;
}
async function write(request: APIRequestContext, id: string, kind: string, inputs: Array<{type: string; [name: string]: unknown}>) {
  const transactionId = randomUUID();
  const response = await request.post(root + "/" + id + "/transactions", {
    headers: { "If-Match": '"1"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1, transactionId, artifactId: id, actorId: "dev-user", intentId: randomUUID(), baseRevision: 1, origin: "local",
      commands: inputs.map(payload => ({ typeId: kind + "." + payload.type, commandId: randomUUID(), payload })),
    },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
}
async function choose(dialog: Locator, name: string, label: string, count: number) {
  const select = dialog.getByRole("combobox", { name });
  await select.selectOption({ label });
  await expect(dialog.getByRole("status")).toHaveText(count ? new RegExp("第 1–" + count + " 条") : "没有匹配的文件");
  await expect(dialog.getByRole("link")).toHaveCount(count);
  checkedControl("工作台", "高级搜索 · " + name, label);
  mark(name);
}

test("高级搜索组合五类正文、名称、时间、所有者和来源，清除条件后从摘要打开原文件", async ({ page, request }, info) => {
  test.setTimeout(60000);
  const ids: string[] = [];
  const key = "海棠" + randomUUID().slice(0, 8);
  const text = "第二阶段 · " + key + " · 场地 + 物料预算";
  const { kinds, commands } = fiveFileContents(text);
  try {
    const titles = ["计划书", "费用明细", "汇报", "需求拆解", "团队讨论"];
    for (const [i, kind] of kinds.entries()) {
      const id = await create(request, kind, "春季项目 · " + titles[i]);
      ids.push(id);
      await write(request, id, kind, [commands[i]!]);
    }
    const imported = await request.post(root + "/import", {
      multipart: { file: { name: key + ".docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        buffer: await readFile(new URL("../../../../fixtures/minimal.docx", import.meta.url)) } },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    ids.push((await imported.json()).id);
    await page.goto("/");
    const fast = page.getByRole("searchbox", { name: "搜索文件" });
    await fast.fill(key);
    await fast.press("Enter");
    const dialog = page.getByRole("dialog", { name: "高级搜索" });
    const query = dialog.getByRole("searchbox");
    await expect(query).toHaveValue(key);
    await expect(dialog.getByRole("link")).toHaveCount(6);
    await choose(dialog, "搜索位置", "仅文件名称", 1);
    await expect(dialog.getByRole("link")).toHaveAttribute("href", "?doc=" + ids[5]);
    await choose(dialog, "搜索位置", "仅正文", 5);
    await expect(dialog.locator("p mark")).toHaveText(Array(5).fill(key));
    await query.evaluate((el: HTMLInputElement) => el.setSelectionRange(0, 0));
    await dialog.screenshot({ path: info.outputPath("advanced-search.png") });
    await page.setViewportSize({ width: 390, height: 844 });
    expect(await dialog.evaluate(el => el.scrollWidth <= el.clientWidth)).toBe(true);
    await expect(dialog.getByRole("link").last()).toBeVisible();
    await page.setViewportSize({ width: 1440, height: 960 });
    for (const label of ["文字文档", "电子表格", "演示文稿", "思维导图", "智能白板"]) {
      await choose(dialog, "文件类型", label, 1);
      await expect(dialog.getByRole("link")).toContainText(text);
    }
    await choose(dialog, "文件类型", "全部类型", 5);
    await choose(dialog, "搜索位置", "名称和正文", 6);
    await choose(dialog, "文件来源", "本地导入", 1);
    await choose(dialog, "文件来源", "在线新建或副本", 5);
    await choose(dialog, "文件来源", "全部来源", 6);
    for (const label of ["今天", "近 7 天", "近 30 天", "不限时间"]) await choose(dialog, "修改时间", label, 6);
    await choose(dialog, "文件范围", "共享给我的", 0);
    await choose(dialog, "文件范围", "我拥有的", 6);
    await choose(dialog, "文件范围", "我可访问的文件", 6);
    await dialog.getByLabel("所有者").fill("missing-user");
    await expect(dialog.getByText("没有匹配的文件")).toBeVisible();
    await dialog.getByLabel("所有者").fill("dev-user");
    await query.fill("计划书 " + key + " +");
    await dialog.getByRole("button", { name: "搜索", exact: true }).click();
    await expect(dialog.getByRole("link")).toHaveAttribute("href", "?doc=" + ids[0]);
    mark("搜索关键词", "所有者", "搜索");
    await dialog.getByText("重置条件").click();
    await expect(query).toHaveValue("");
    await expect(dialog.getByLabel("所有者")).toHaveValue("");
    mark("重置条件");
    await dialog.getByRole("button", { name: "关闭高级搜索" }).click();
    await expect(dialog).toBeHidden();
    await expect(fast).toHaveValue(key);
    mark("关闭高级搜索");
    await page.getByRole("button", { name: "高级搜索" }).click();
    await expect(dialog.getByRole("link")).toHaveCount(6);
    checkedControl("工作台", "文件筛选栏", "高级搜索");
    await dialog.locator('a[href="?doc=' + ids[0] + '"]').click();
    await expect(page.locator(".block-row__content").first()).toHaveText(text);
    for (const id of ids.slice(0, 5)) expect((await (await request.get(root + "/" + id)).json()).version).toBe(2);
  } finally {
    for (const id of ids) await request.delete(root + "/" + id);
  }
});

test("表格共享搜索按每次请求的可见区域生成摘要，撤权后不残留共享结果", async ({ page, request }) => {
  const user = await fixtureMember("reader-" + randomUUID());
  const key = randomUUID().slice(0, 10);
  const id = await create(request, "spreadsheet", "共享清单");
  const url = root + "/" + id;
  const acl = url + "/collaborators/" + user;
  const search = async (q: string, identity: string) => {
    const response = await request.get(root, { params: { scope: "search", access: "all", q }, headers: as(identity) });
    expect(response.headers()["cache-control"]).toContain("no-store");
    return (await response.json()).matches;
  };
  try {
    const secret = "隐藏" + key;
    const visible = "公开" + key;
    await write(request, id, "spreadsheet", [secret, visible].map((value, column) => ({ type: "setCell", sheetId: "sheet-1", row: 0, column, value })));
    expect((await request.put(acl, { data: { role: "viewer" } })).ok()).toBeTruthy();
    expect(await search(secret, "dev-user")).toHaveLength(1);
    expect(await search(secret, user)).toHaveLength(1);
    const rule = { sheetId: "sheet-1", range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, defaultAccess: "hidden", members: {} };
    const protection = await request.put(url + "/spreadsheet-protections", { data: { expectedVersion: 0, expectedRevision: 2, rules: [rule] } });
    expect(protection.ok(), await protection.text()).toBeTruthy();
    expect(await search(secret, user)).toEqual([]);
    expect(await search(secret, "dev-user")).toHaveLength(1);
    await signInAs(page, as(user));
    await page.goto("/");
    await expect(page.getByText("共享清单", { exact: true })).toHaveCount(0);
    await page.getByRole("button", { name: "高级搜索" }).click();
    const dialog = page.getByRole("dialog", { name: "高级搜索" });
    await dialog.getByRole("searchbox").fill(visible);
    await expect(dialog.getByRole("link")).toContainText(visible);
    await expect(dialog.getByRole("link")).toHaveAttribute("href", "?doc=" + id + "&shared=1");
    await expect(dialog).not.toContainText(secret);
    expect((await request.delete(acl)).ok()).toBeTruthy();
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(dialog.getByRole("status")).toHaveText("没有匹配的文件");
    expect(await search(visible, user)).toEqual([]);
    await page.context().setOffline(true);
    await dialog.getByRole("button", { name: "搜索", exact: true }).click();
    await expect(dialog.getByRole("status")).toContainText("无法获取最新结果");
    await expect(dialog.getByRole("link")).toHaveCount(0);
  } finally {
    await page.context().setOffline(false);
    await request.delete(url);
  }
});

test("高级搜索两页结果无重叠，改词返回首页，退出时恢复焦点", async ({ page, request }) => {
  const prefix = randomUUID();
  const ids: string[] = [];
  try {
    for (let i = 0; i < 21; i++) ids.push(await create(request, "document", prefix + " 第" + i + "份"));
    await page.goto("/");
    const trigger = page.getByRole("button", { name: "高级搜索" });
    await trigger.click();
    const dialog = page.getByRole("dialog", { name: "高级搜索" });
    const query = dialog.getByRole("searchbox");
    await query.fill(prefix);
    const previous = dialog.getByRole("button", { name: "上一页" });
    const next = dialog.getByRole("button", { name: "下一页" });
    const links = dialog.getByRole("link");
    await expect(links).toHaveCount(20);
    await expect(previous).toBeDisabled();
    const first = await links.evaluateAll(rows => rows.map(row => row.getAttribute("href")));
    await next.click();
    await expect(links).toHaveCount(1);
    await expect(next).toBeDisabled();
    const second = await links.first().getAttribute("href");
    expect([...first, second].sort()).toEqual(ids.map(id => "?doc=" + id).sort());
    await previous.click();
    await expect(links).toHaveCount(20);
    await expect(links.first()).toHaveAttribute("href", first[0]!);
    mark("上一页", "下一页");
    await next.click();
    await expect(links).toHaveCount(1);
    await query.fill(prefix + " 第8份");
    await expect(links.first()).toHaveAttribute("href", "?doc=" + ids[8]);
    await expect(previous).toHaveCount(0);
    await page.keyboard.press("Escape");
    await expect(dialog).toBeHidden();
    await expect(trigger).toBeFocused();
  } finally {
    for (const id of ids) await request.delete(root + "/" + id);
  }
});

test("从十个工作台模板新建，改名后仍能按原始模板精确查找", async ({ page, request }) => {
  test.setTimeout(120000);
  const prefix = randomUUID();
  const labels = ["会议纪要", "工作计划", "销售业绩看板", "项目进度跟踪表", "商业汇报演示",
    "产品发布路演", "业务流程图白板", "SWOT 分析画布", "产品规划脑图", "季度 OKR 拆解"];
  const ids: string[] = [];
  try {
    for (const label of labels) {
      await page.goto("/");
      await page.getByRole("button", { name: "新建文件", exact: true }).click();
      await page.getByRole("tab", { name: "模板新建" }).click();
      const creation = page.waitForResponse(r => r.url().endsWith("/api/artifacts") && r.request().method() === "POST");
      await page.getByRole("menuitem").filter({ hasText: label }).click();
      const id: string = (await (await creation).json()).id;
      ids.push(id);
      await page.waitForURL(url => url.searchParams.get("doc") === id);
      const rename = await request.patch(root + "/" + id, { data: { title: prefix + " 同名文件" } });
      expect(rename.ok(), await rename.text()).toBeTruthy();
    }
    ids.push(await create(request, "document", prefix + " 会议纪要"));
    await page.goto("/");
    await page.getByRole("button", { name: "高级搜索" }).click();
    const dialog = page.getByRole("dialog", { name: "高级搜索" });
    await dialog.getByRole("searchbox").fill(prefix);
    await expect(dialog.getByRole("link")).toHaveCount(11);
    for (const [index, label] of labels.entries()) {
      await choose(dialog, "创建模板", label, 1);
      await expect(dialog.getByRole("link")).toHaveAttribute("href", "?doc=" + ids[index]);
    }
    await choose(dialog, "创建模板", "全部模板", 11);
    checkedControl("工作台", "工作台新建", "新建文件");
    checkedControl("工作台", "创建类型", "模板新建");
    for (const label of labels) checkedControl("工作台", "模板新建", label);
  } finally {
    for (const id of ids) await request.delete(root + "/" + id);
  }
});

test("工作台新建五类文件并通过两处导入入口逐字节核对 DOCX 原件", async ({ page, request }) => {
  test.setTimeout(90000);
  const ids: string[] = [];
  const kinds = { 文档: "document", 表格: "spreadsheet", 幻灯片: "presentation", 导图: "mindmap", 白板: "whiteboard" };
  const open = page.getByRole("button", { name: "新建文件", exact: true });
  const menu = page.getByRole("tabpanel", { name: "在线文档" });
  try {
    for (const [label, kind] of Object.entries(kinds)) {
      await page.goto("/");
      await open.click();
      await page.getByRole("tab", { name: "模板新建" }).click();
      await page.getByRole("tab", { name: "在线文档" }).click();
      await expect(menu).toBeVisible();
      const creation = page.waitForResponse(r => r.url().endsWith("/api/artifacts") && r.request().method() === "POST");
      await menu.getByText(label, { exact: true }).click();
      const id: string = (await (await creation).json()).id;
      ids.push(id);
      await page.waitForURL(url => url.searchParams.get("doc") === id);
      const snapshot = await (await request.get(root + "/" + id + "/snapshot")).json();
      expect(snapshot.artifact.payload.kind).toBe(kind);
      checkedControl("工作台", "在线文档", label);
    }
    checkedControl("工作台", "创建类型", "在线文档");
    const original = await readFile(new URL("../../../../fixtures/minimal.docx", import.meta.url));
    for (const direct of [true, false]) {
      await page.goto("/");
      if (!direct) await open.click();
      const button = direct ? page.locator(".head-actions").getByText("导入文件") : menu.getByText("上传导入本地文件");
      const [picker] = await Promise.all([page.waitForEvent("filechooser"), button.click()]);
      const upload = page.waitForResponse(r => new URL(r.url()).pathname === "/api/artifacts/import" && r.request().method() === "POST");
      await picker.setFiles({ name: "文档原件.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: original });
      const id: string = (await (await upload).json()).id;
      ids.push(id);
      await page.waitForURL(url => url.searchParams.get("doc") === id);
      const source = await request.get(root + "/" + id + "/source");
      expect(source.ok()).toBeTruthy();
      expect((await source.body()).equals(original)).toBeTruthy();
      checkedControl("工作台", direct ? "工作台新建" : "在线文档", direct ? "导入文件" : "上传导入本地文件");
    }
  } finally {
    for (const id of ids) await request.delete(root + "/" + id);
  }
});

function fiveFileContents(text: string) {
  const kinds = ["document", "spreadsheet", "presentation", "mindmap", "whiteboard"];
  const commands = [
    { type: "replaceBlockText", blockId: "block-1", content: { text, runs: [] } },
    { type: "setCell", sheetId: "sheet-1", row: 1, column: 0, value: text },
    { type: "createSlide", index: 0, slide: { id: "slide", orderKey: "a", name: "首页", notes: text } },
    { type: "addNode", nodeId: "node", parentId: null, index: 0, attrs: {}, content: { text, runs: [] } },
    { type: "addElement", index: 0, element: { id: "note", typeId: "whiteboard.text", attrs: { text },
      transform: { x: 0, y: 0, width: 220, height: 60, rotation: 0 } } },
  ];
  return { kinds, commands };
}

test("五类文件转交后共享搜索重新判定角色，原所有者看不到隐藏内容，撤权后清空摘要", async ({ page, request }, info) => {
  test.setTimeout(60000);
  const ids: string[] = [];
  const key = "交接" + randomUUID().slice(0, 8);
  const { kinds, commands } = fiveFileContents(key);
  const recipient = "design-02", headers = as(recipient);
  try {
    for (const [index, kind] of kinds.entries()) {
      const id = await create(request, kind, "交付材料 " + kind);
      ids.push(id);
      await write(request, id, kind, [commands[index]!]);
      expect((await request.put(root + "/" + id + "/collaborators/" + recipient, {data:{role:"viewer"}})).ok()).toBe(true);
    }
    const query = root + "?scope=search&q=" + encodeURIComponent(key);
    const hits = async (access: string, actor: string) => {
      const response = await request.get(query + "&access=" + access, {headers:as(actor)});
      expect(response.ok()).toBe(true);
      return (await response.json()).matches.map((item:{id:string}) => item.id).sort();
    };
    expect(await hits("shared", recipient)).toEqual([...ids].sort());
    await page.goto("/");
    await page.getByRole("button", { name: "高级搜索" }).click();
    const dialog = page.getByRole("dialog", { name: "高级搜索" });
    await dialog.getByRole("searchbox").fill(key);
    await expect(dialog.getByRole("link")).toHaveCount(5);
    await choose(dialog, "文件范围", "我拥有的", 5);
    const sheet = ids[1]!;
    const rule = { sheetId: "sheet-1", range: { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 }, defaultAccess: "hidden", members: {} };
    const protection = await request.put(root + "/" + sheet + "/spreadsheet-protections", {
      data: { expectedVersion: 0, expectedRevision: 2, rules: [rule] }
    });
    expect(protection.ok(), await protection.text()).toBe(true);
    const visible = ids.filter(id => id !== sheet).sort();
    expect(await hits("shared", recipient)).toEqual(visible);
    for (const id of ids) {
      const url = root + "/" + id + "/ownership";
      const plan = await request.get(url + "?userId=" + recipient);
      expect(plan.ok()).toBe(true);
      const result = await request.put(url, {
        headers: { "If-Match": '"2"', "x-transaction-id": randomUUID() }, data: await plan.json()
      });
      expect(result.status(), await result.text()).toBe(204);
    }
    expect(await hits("owned", recipient)).toEqual([...ids].sort());
    expect(await hits("shared", "dev-user")).toEqual(visible);
    const refresh = () => page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await refresh();
    await expect(dialog.getByRole("status")).toHaveText("没有匹配的文件");
    await choose(dialog, "文件范围", "共享给我的", 4);
    for (const id of visible) {
      await expect(dialog.locator('a[href="?doc=' + id + '&shared=1"]')).toContainText(recipient + " · 可编辑");
    }
    await dialog.screenshot({path:info.outputPath("transfer-search.png")});
    for (const id of ids) {
      expect((await request.delete(root + "/" + id + "/collaborators/dev-user", {headers})).ok()).toBe(true);
    }
    await refresh();
    await expect(dialog.getByRole("status")).toHaveText("没有匹配的文件");
    await expect(dialog).not.toContainText(key);
  } finally {
    for (const id of ids) {
      const response = await request.delete(root + "/" + id, { headers });
      if (!response.ok()) await request.delete(root + "/" + id);
    }
  }
});

test("高级搜索仅自动重试一次版本冲突，保留原条件，权限错误不重试且清除旧摘要", async ({page, request}) => {
  const key = "并行搜索-" + randomUUID();
  const id = await create(request, "document", key);
  const calls: string[] = [];
  try {
    await page.goto("/");
    await page.route("**/api/artifacts?scope=search**", async route => {
      calls.push(route.request().url());
      if (calls.length === 2) return route.continue();
      const forbidden = calls.length >= 5;
      return route.fulfill({ status: forbidden ? 403 : 409, json: {
        error: "search", code: forbidden ? "forbidden" : "version_conflict",
        retryable: !forbidden, requestId: randomUUID(),
      } });
    });
    await page.getByRole("searchbox", {name:"搜索文件"}).fill(key);
    await page.getByRole("button", {name:"高级搜索",exact:true}).click();
    const dialog = page.getByRole("dialog", {name:"高级搜索"});
    await expect(dialog.getByRole("link")).toHaveCount(1);
    expect(calls).toHaveLength(2);
    expect(calls[0]).toEqual(calls[1]);
    expect(new URL(calls[0]!).searchParams.get("q")).toBe(key);
    await dialog.getByRole("button", {name:"搜索",exact:true}).click();
    await expect(dialog.getByRole("status")).toContainText("文件正在更新");
    await expect(dialog.getByRole("link")).toHaveCount(0);
    expect(calls).toHaveLength(4);
    await dialog.getByRole("button", {name:"搜索",exact:true}).click();
    await expect(dialog.getByRole("status")).toContainText("无权搜索");
    expect(calls).toHaveLength(5);
    await expect(dialog.getByRole("searchbox")).toHaveValue(key);
    mark("搜索");
  } finally { await request.delete(root+"/"+id); }
});
