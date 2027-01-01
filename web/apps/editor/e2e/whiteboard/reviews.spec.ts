import { actorHeaders, actorSession, hasTestIdentities } from "../support/officeIdentity.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type Page } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";
import type { WhiteboardReviewPage } from "@open-office/schema/api";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";

const base = "http://127.0.0.1:8788/api/artifacts";
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const canvas = (page: Page) => page.getByLabel("白板画布", { exact: true });
const panel = (page: Page) => page.getByRole("complementary", { name: "白板评论" });
const asUsers = hasTestIdentities;

const board = test.extend<{ id: string }>({
  id: async ({ request, page }, use) => {
    const response = await request.post(base, { data: { kind: "whiteboard", title: "E2E 白板讨论" } });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json();
    try {
      await page.goto(`/?doc=${id}`);
      await expect(button(page, "一键插入流程图")).toBeVisible();
      await use(id);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  },
});

board("comments and replies across sessions survive pan, reload, resolution and reopening without a scene revision", async ({ page, request, browser, id }, info) => {
  const read = async () => await (await request.get(`${base}/${id}/reviews`)).json() as WhiteboardReviewPage;
  const snapshot = async () => (await request.get(`${base}/${id}/snapshot`)).json();
  const before = await snapshot();
  if (asUsers) {
    for (const [user, role] of [["alice", "editor"], ["reader", "viewer"]]) {
      expect((await request.put(`${base}/${id}/collaborators/${user}`, { data: { role } })).ok()).toBeTruthy();
    }
  }
  const other = await browser.newPage(asUsers ? actorSession(actorHeaders("alice")) : {});
  try {
    const area = canvas(page);
    await button(page, "放大画布").click();
    await button(page, "添加评论 (C)").click();
    await area.click({ position: { x: 430, y: 280 } });
    await panel(page).getByLabel("评论内容").fill("此处调整标题");
    await button(page, "发送评论").click();
    await expect(panel(page).getByRole("article")).toContainText("此处调整标题");
    checkedControl("白板","主工具栏","添加评论 (C)");
    for (const label of ["评论内容","发送评论"]) checkedControl("白板","添加评论",label);
    const point = (await read()).threads[0].anchor;
    expect(point.revision).toBe(1);
    await page.reload();
    const pin = area.getByRole("button", { name: /查看评论 dev-user/ });
    await expect(pin).toBeVisible();
    const rect = (await area.boundingBox())!;
    const mark = (await pin.boundingBox())!;
    expect(mark.x + 3 - rect.x).toBeCloseTo(point.x, 0);
    expect(mark.y + mark.height - rect.y).toBeCloseTo(point.y, 0);
    await pin.click();
    await other.goto(page.url());
    await button(other, "白板评论列表").click();
    await panel(other).getByLabel("搜索白板评论").fill("没有此内容");
    await expect(panel(other)).toContainText("没有匹配的评论");
    await panel(other).getByLabel("搜索白板评论").fill("标题");
    await panel(other).getByRole("button", { name: /此处调整标题/ }).click();
    await panel(other).getByLabel("回复内容").fill("已核对字号");
    await panel(other).getByLabel("回复内容").press("ControlOrMeta+Enter");
    await expect(panel(other).getByRole("article")).toHaveCount(2);
    await expect(panel(page)).toContainText("已核对字号");
    expect((await read()).threads[0].messages.map(m => m.authorId)).toEqual(["dev-user", asUsers ? "alice" : "dev-user"]);
    await page.screenshot({ path: info.outputPath("thread.png") });
    await button(page, "解决评论").click();
    await expect(panel(page)).toContainText("这条评论已解决");
    await button(page, "关闭评论").click();
    await expect(pin).toHaveCount(0);
    await button(page, "白板评论列表").click();
    await button(page, "已解决").click();
    await expect(panel(page)).toContainText("此处调整标题");
    await button(page, "未解决").click();
    await expect(panel(page)).not.toContainText("此处调整标题");
    await button(page, "已解决").click();
    await panel(page).getByRole("button", { name: /此处调整标题/ }).click();
    await button(page, "重新打开").click();
    await expect(panel(page).getByLabel("回复内容")).toBeVisible();
    expect((await read()).threads[0]).toMatchObject({ state: "open", stateVersion: 2, anchor: point });
    expect(await snapshot()).toEqual(before);
    checkedControl("白板","顶栏","白板评论列表");
    for (const label of ["已解决","未解决","搜索白板评论"]) checkedControl("白板","评论列表",label);
    for (const label of ["回复内容","解决评论"]) checkedControl("白板","回复评论",label);
    for (const label of ["关闭评论","重新打开"]) checkedControl("白板","已解决的评论",label);
    await expect(button(page, "撤销")).toBeDisabled();
    for (const format of ["json", "svg", "html"]) {
      const download = await request.get(`${base}/${id}/export/${format}`);
      expect(download.ok()).toBeTruthy();
      expect(await download.text()).not.toMatch(/此处调整标题|已核对字号/);
    }
    if (asUsers) {
      const reader = await browser.newPage(actorSession(actorHeaders("reader")));
      try {
        await reader.goto(page.url());
        await button(reader, "白板评论列表").click();
        await expect(button(reader, "添加评论 (C)")).toHaveCount(0);
        await panel(reader).getByRole("button", { name: /此处调整标题/ }).click();
        await expect(panel(reader)).toContainText("已核对字号");
        await expect(panel(reader).getByLabel("回复内容")).toHaveCount(0);
        await expect(button(reader, "解决评论")).toHaveCount(0);
      } finally { await reader.close(); }
      expect((await request.delete(`${base}/${id}/collaborators/alice`)).ok()).toBeTruthy();
      await expect(other.getByRole("button", { name: "返回文件列表" })).toBeVisible();
      await expect(canvas(other)).toHaveCount(0);
      await expect(other.locator("body")).not.toContainText("已核对字号");
    }
  } finally { await other.close(); }
});

board("lost comment response retains draft and resends the same message without duplicates", async ({ page, id, request }) => {
  await page.route(`**/artifacts/${id}/reviews`, async route => {
    if (route.request().method() !== "POST") return route.continue();
    await route.fetch();
    await route.abort("failed");
    await page.unroute(`**/artifacts/${id}/reviews`);
  });
  await page.keyboard.press("c");
  await canvas(page).click({ position: { x: 670, y: 330 } });
  const input = panel(page).getByLabel("评论内容");
  await input.fill("只发一次");
  await button(page, "发送评论").click();
  await expect(panel(page).getByRole("alert")).toBeVisible();
  await expect(input).toHaveValue("只发一次");
  await button(page, "发送评论").click();
  await expect(panel(page).getByRole("article")).toHaveCount(1);
  const data = await (await request.get(`${base}/${id}/reviews`)).json() as WhiteboardReviewPage;
  expect(data.threads).toHaveLength(1);
  expect(data.threads[0].messages).toHaveLength(1);
  checkedControl("白板", "添加评论", "评论内容");
  checkedControl("白板", "添加评论", "发送评论");
});

board("sticky author toggle persists, exports only when visible and undoes independently of comments", async ({ page, request, id }) => {
  const read = async () => {
    const { artifact } = await (await request.get(`${base}/${id}/snapshot`)).json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "whiteboard") throw new Error("白板类型错误");
    return { revision: artifact.revision, attrs: artifact.payload.data.elements[0]?.attrs };
  };
  const svg = async () => (await request.get(`${base}/${id}/export/svg`)).text();
  await page.keyboard.press("n");
  await canvas(page).click({ position: { x: 500, y: 350 } });
  const editor = page.getByRole("textbox", { name: "便签文字" });
  await editor.fill("确认日期");
  await editor.blur();
  await expect.poll(read).toMatchObject({ revision: 3, attrs: { text: "确认日期", author: "dev-user", showAuthor: true } });
  const author = page.getByLabel("便签作者");
  await expect(author).toHaveText("dev-user");
  expect(await svg()).toContain("dev-user");
  await button(page, "隐藏作者").click();
  await expect.poll(read).toMatchObject({ revision: 4, attrs: { author: "dev-user", showAuthor: false } });
  expect(await svg()).not.toContain("dev-user");
  await page.reload();
  await expect(page.locator(".wb-sticky")).toContainText("确认日期");
  await expect(author).toHaveCount(0);
  checkedControl("白板","便签属性","隐藏作者");
  await page.keyboard.press("c");
  await page.locator(".wb-sticky").evaluate(el => {
    if (getComputedStyle(el).pointerEvents !== "none") throw new Error("对象遮挡评论落点");
  });
  await canvas(page).click({ position: { x: 500, y: 350 } });
  await panel(page).getByLabel("评论内容").fill("便签上的评论");
  await button(page, "发送评论").click();
  await expect(panel(page).getByRole("article")).toBeVisible();
  await button(page, "关闭评论").click();
  await button(page, "撤销").click();
  await expect(author).toBeVisible();
  await expect.poll(read).toMatchObject({ revision: 5, attrs: { showAuthor: true } });
  await expect(page.locator(".wb-review-pin")).toHaveCount(1);
  await button(page, "重做").click();
  await expect.poll(read).toMatchObject({ revision: 6, attrs: { showAuthor: false } });
});

board("owner grants and removes whiteboard access through the share panel", async ({ page, browser, request, id }) => {
  await button(page, "分享").click();
  const share = page.getByRole("complementary", { name: "白板分享" });
  const link = await share.getByLabel("白板链接").inputValue();
  expect(new URL(link).searchParams.get("shared")).toBe("1");
  expect(new URL(link).searchParams.get("doc")).toBe(id);
  await share.getByLabel("白板链接").click();
  expect(await share.getByLabel("白板链接").evaluate((e: HTMLInputElement) => e.value.slice(e.selectionStart!,e.selectionEnd!))).toBe(link);
  await page.evaluate(() => { Object.defineProperty(navigator,"clipboard",{
    configurable:true, value:{ writeText:async (text:string) => { document.body.dataset.copied = text; } },
  }); });
  await share.getByText("复制链接").click();
  await expect(page.locator("body")).toHaveAttribute("data-copied",link);
  await share.getByText("关闭").click();
  await expect(share).toBeHidden();
  await button(page,"分享").click();
  const grant = async (edit: boolean) => {
    await share.getByLabel("用户 ID").fill("teammate");
    if (edit) {
      await share.getByRole("combobox", { name: "权限" }).click();
      await page.getByRole("option", { name: "可编辑" }).click();
    }
    await share.getByRole("button", { name: "保存权限" }).click();
    const row = share.getByRole("listitem");
    await expect(row.getByRole("button", { name: "调整权限 teammate" })).toHaveText(edit ? "teammate · 可编辑" : "teammate · 可查看");
    await expect(row.getByRole("button", { name: "转交所有权给 teammate" })).toBeEnabled();
    await expect(row.getByRole("button", { name: "移除 teammate" })).toBeEnabled();
  };
  await grant(false);
  const teammate = asUsers ? await browser.newPage(actorSession(actorHeaders("teammate"))) : null;
  try {
    if (teammate) {
      await teammate.goto(link);
      await expect(teammate.getByRole("main", { name: "只读白板" })).toBeVisible();
      await expect(button(teammate, "便签 (N)")).toHaveCount(0);
    }
    await grant(true);
    checkedControl("白板","顶栏","分享");
    for (const label of ["关闭","白板链接","复制链接","用户 ID","权限","保存权限"]) checkedControl("白板","分享与授权",label);
    if (teammate) {
      const renamed: string[] = [];
      teammate.on("request", req => { if (req.method() === "PATCH" && req.url().endsWith(id)) renamed.push(req.url()); });
      await button(teammate, "白板评论列表").click();
      await expect(button(teammate, "一键插入流程图")).toBeVisible();
      const sharedTitle = teammate.getByLabel("白板标题");
      await expect(sharedTitle).toHaveAttribute("readonly","");
      await sharedTitle.focus();
      await sharedTitle.blur();
      expect(renamed).toEqual([]);
      await teammate.keyboard.press("n");
      await canvas(teammate).click({ position: { x: 500, y: 300 } });
      const field = teammate.getByLabel("便签文字");
      await field.fill("编辑者创建的便签");
      await field.blur();
      await expect.poll(async () => (await (await request.get(`${base}/${id}/snapshot`)).json()).artifact.revision).toBe(3);
      await expect(canvas(page).getByLabel("便签作者")).toHaveText("teammate");
      await expect(canvas(page).locator(".wb-sticky")).toContainText("编辑者创建的便签");
    }
    if (teammate) {
      await share.getByRole("combobox", { name: "权限" }).click();
      await page.getByRole("option", { name: "可查看" }).click();
      await grant(false);
      await button(teammate, "白板评论列表").click();
      await expect(teammate.getByRole("main", { name: "只读白板" })).toBeVisible();
      await expect(canvas(teammate).locator(".wb-sticky")).toContainText("编辑者创建的便签");
      await expect(button(teammate, "便签 (N)")).toHaveCount(0);
    }
    await share.getByRole("button", { name: "移除 teammate" }).click();
    await expect(share.getByRole("listitem")).toHaveCount(0);
    if (teammate) {
      await teammate.reload();
      await expect(teammate.getByRole("button", { name: "返回文件列表" })).toBeVisible();
      await expect(canvas(teammate)).toHaveCount(0);
    }
    checkedControl("白板", "分享与授权", "移除成员");
  } finally { await teammate?.close(); }
});

board("sticky style controls persist independently and undo exactly once per toolbar change", async ({ page, request, id }, info) => {
  const read = async () => {
    const { artifact } = await (await request.get(`${base}/${id}/snapshot`)).json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "whiteboard") throw new Error("白板类型错误");
    return { revision: artifact.revision, attrs: artifact.payload.data.elements[0]?.attrs };
  };
  await button(page, "便签 (N)").click();
  await button(page, "便签颜色 暖黄").click();
  const editor = page.getByLabel("便签文字");
  await editor.fill("周三确认交付时间");
  await editor.blur();
  const props = page.getByRole("toolbar", { name: "对象属性浮窗" });
  const choose = async (name: string, option: string) => {
    await props.getByRole("combobox", { name, exact: true }).click();
    await page.getByRole("option", { name: option, exact: true }).click();
  };
  await expect.poll(read).toMatchObject({ revision: 3, attrs: { fill: "#fff3a8", author: "dev-user" } });
  await expect(props.getByRole("combobox", { name: "字号", exact: true })).toHaveText("15");
  await props.getByRole("button", { name: "填充颜色" }).click();
  await page.getByRole("option", { name: "填充 #d3f9d8" }).click();
  await expect.poll(read).toMatchObject({ revision: 4, attrs: { fill: "#d3f9d8" } });
  await choose("字号", "24");
  await expect.poll(read).toMatchObject({ revision: 5, attrs: { fontSize: 24 } });
  await choose("表情反应", "💡");
  await expect.poll(read).toMatchObject({ revision: 6, attrs: { reaction: "💡" } });
  const actions = [
    ["加粗", "bold"], ["斜体", "italic"], ["下划线", "underline"], ["删除线", "strikethrough"],
  ] as const;
  for (const [index, [control, field]] of actions.entries()) {
    await props.getByRole("button", { name: control, exact: true }).click();
    await expect.poll(read).toMatchObject({ revision: 7 + index, attrs: { [field]: true } });
  }
  await props.getByRole("button", { name: "文字颜色" }).click();
  await page.getByRole("option", { name: "文字颜色 #2458d3" }).click();
  await expect.poll(read).toMatchObject({ revision: 11, attrs: { color: "#2458d3" } });
  const styled = (await read()).attrs;
  await props.getByRole("button", { name: "切换对齐" }).click();
  await expect.poll(read).toMatchObject({ revision: 12, attrs: { align: "center" } });
  await page.reload();
  const sticky = page.locator(".wb-sticky");
  await expect(sticky).toHaveCSS("background-color", "rgb(211, 249, 216)");
  await expect(sticky.locator(".wb-sticky__reaction")).toHaveText("💡");
  const body = sticky.locator(".wb-sticky__body");
  for (const [property, value] of [
    ["text-align", "center"], ["color", "rgb(36, 88, 211)"], ["font-size", "24px"],
    ["font-weight", "700"], ["font-style", "italic"], ["text-decoration-line", "underline line-through"],
  ]) await expect(body).toHaveCSS(property, value);
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 13, attrs: styled });
  await button(page, "重做").click();
  await expect.poll(read).toMatchObject({ revision: 14, attrs: { align: "center", author: "dev-user" } });
  await sticky.click();
  await expect(props).toBeVisible();
  for (const label of ["填充颜色","字号","表情反应","文字颜色","切换对齐", ...actions.map(([control]) => control)])
    checkedControl("白板","便签属性",label);
  await page.screenshot({ path: info.outputPath("sticky.png") });
});

board("列表新增和三种评论状态的关闭、返回、定位、发送不产生场景版本", async ({ page, request, id }) => {
  const snapshot = async () => (await request.get(base + "/" + id + "/snapshot")).json();
  const before = await snapshot();
  const drawer = panel(page);
  const open = async () => {
    await button(page, "白板评论列表").click();
    await expect(drawer).toBeVisible();
  };
  const close = async (area: string) => {
    await button(page, "关闭评论").click();
    await expect(drawer).toBeHidden();
    checkedControl("白板",area,"关闭评论");
  };
  const back = async (area: string) => {
    await button(page,"‹ 全部评论").click();
    await expect(drawer.getByLabel("搜索白板评论")).toBeVisible();
    checkedControl("白板",area,"‹ 全部评论");
  };
  const add = async () => {
    await button(page,"添加评论").click();
    await canvas(page).click({position:{ x:290,y:260 }});
    await expect(drawer.getByLabel("评论内容")).toBeVisible();
  };
  await open();
  await close("评论列表");
  await open();
  await add();
  await close("添加评论");
  await open();
  await add();
  await back("添加评论");
  await add();
  await drawer.getByLabel("评论内容").fill("复核落点");
  await button(page,"发送评论").click();
  await expect(drawer.getByRole("article")).toContainText("复核落点");
  checkedControl("白板","评论列表","添加评论");
  await drawer.getByLabel("回复内容").fill("回复样本");
  await button(page,"发送回复").click();
  await expect(drawer.getByRole("article").last()).toContainText("回复样本");
  checkedControl("白板","回复评论","发送回复");
  await close("回复评论");
  await open();
  for (const area of ["回复评论","已解决的评论"]) {
    const resolved = area === "已解决的评论";
    if (resolved) await button(page,"已解决").click();
    const row = drawer.getByRole("button",{name:/复核落点/});
    await row.click();
    await button(page,"放大画布").click();
    const scene = page.locator(".wb-scene");
    const moved = await scene.getAttribute("style");
    await button(page,"定位到画布").click();
    await expect(scene).not.toHaveAttribute("style",moved!);
    checkedControl("白板",area,"定位到画布");
    await back(area);
    if (!resolved) {
      await row.click();
      await button(page,"解决评论").click();
      await expect(drawer).toContainText("这条评论已解决");
      await back("已解决的评论");
    }
  }
  expect(await snapshot()).toEqual(before);
});
