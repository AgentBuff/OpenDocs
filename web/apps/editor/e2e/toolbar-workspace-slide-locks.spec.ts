import { actorHeaders, actorSession } from "./support/officeIdentity.js";
import { expect, test, type Page } from "@playwright/test";
import { insertFixture } from "./support/insertFixture.js";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts/";
const pages = (page: Page) => page.locator(".presentation-studio__thumbnail");
const textNode = (page: Page) => page.locator(".presentation-studio__stage .presentation-studio__node").first();
const notes = (page: Page) => page.getByLabel("底部备注栏");
const start = (page: Page, name: string) => page.getByRole("toolbar", { name: "开始工具栏" }).getByRole("button", { name, exact: true });
const lock = (page: Page) => page.locator(".ppt-page-lock");

test("幻灯片多人同页自动锁定，允许异页保存，结束输入后恢复编辑", async ({ browser, request, page }, info) => {
  test.setTimeout(75000);
  const file = await insertFixture(request, page, "presentation");
  const url = root + file.id;
  const peer = await browser.newPage({ ...actorSession(actorHeaders("design-01")), viewport: { width: 1440, height: 960 } });
  const readLocks = async () => (await (await request.get(url + "/presence")).json()).slideLocks as { slideId: string; mine: boolean }[];
  try {
    await file.commit(() => start(page, "创建首张幻灯片").click());
    await file.commit(() => start(page, "文本框").click());
    const deck = await file.commit(() => start(page, "新建幻灯片").click());
    await pages(page).first().click();
    await expect.poll(readLocks).toHaveLength(0);
    expect((await request.put(url + "/collaborators/design-01", { data: { role: "editor" } })).ok()).toBeTruthy();
    await peer.goto("/?doc=" + file.id + "&shared=1");
    await expect(pages(peer)).toHaveCount(2);
    await textNode(peer).click();
    await expect.poll(readLocks).toHaveLength(0);
    const before = await file.snapshot();
    await textNode(page).dblclick();
    const field = page.getByLabel("编辑文本对象");
    await field.fill("春季发布会");
    await expect(lock(peer)).toContainText("正在编辑此页 · 只读");
    await expect(pages(peer).first().locator(".ppt-editor-avatar")).toBeVisible();
    await expect(pages(peer).first()).toHaveAccessibleDescription(/正在编辑/);
    await expect(pages(peer).first().getByRole("img")).toHaveCount(1);
    await expect(pages(peer).last().locator(".ppt-editor-avatar")).toHaveCount(0);
    await expect.poll(readLocks).toMatchObject([{ slideId: deck.slides[0]!.id, mine: true }]);
    await peer.screenshot({ path: info.outputPath("lock.png") });
    await textNode(peer).dblclick();
    await expect(peer.getByLabel("编辑文本对象")).toHaveCount(0);
    await peer.keyboard.press("F2");
    await expect(peer.getByLabel("编辑文本对象")).toHaveCount(0);
    await expect(notes(peer)).toBeDisabled();
    await expect(start(peer, "文本框")).toBeDisabled();
    await start(peer, "文本框").evaluate((btn: HTMLButtonElement) => btn.click());
    expect(await file.snapshot()).toEqual(before);
    checkedGuard("幻灯片", "开始 · 页面工具", "文本框");
    await pages(peer).last().click();
    await expect(notes(peer)).toBeEnabled();
    await notes(peer).fill("第二页讲解要点");
    await expect.poll(readLocks).toHaveLength(2);
    await expect(pages(page).last().locator(".ppt-editor-avatar")).toBeVisible();
    await notes(peer).blur();
    await expect.poll(async () => (await file.snapshot()).model.slides[1]?.notes).toBe("第二页讲解要点");
    await expect(field).toHaveValue("春季发布会");
    await expect.poll(readLocks).toHaveLength(1);
    await pages(peer).first().click();
    await expect(lock(peer)).toContainText("只读");
    await field.press("ControlOrMeta+Enter");
    await expect.poll(async () => (await file.snapshot()).revision).toBe(before.revision + 2);
    await expect.poll(readLocks).toHaveLength(0);
    await expect(lock(peer)).toHaveCount(0);
    await expect(textNode(peer)).toContainText("春季发布会");
    await expect(start(peer, "文本框")).toBeEnabled();
    await start(peer, "文本框").click();
    await expect.poll(async () => (await file.snapshot()).model.slides[0]?.nodes.length).toBe(2);
    expect((await file.snapshot()).model.slides[1]?.notes).toBe("第二页讲解要点");
    checkedControl("幻灯片", "开始 · 页面工具", "文本框");
  } finally { await peer.close(); await file.remove(); }
});

test("幻灯片编辑心跳续期，断网超时后自动释放，不产生内容版本", async ({ page, request }) => {
  test.setTimeout(65000);
  const file = await insertFixture(request, page, "presentation");
  try {
    await file.commit(() => start(page, "创建首张幻灯片").click());
    const url = root + file.id + "/presence";
    const count = async () => (await (await request.get(url)).json()).slideLocks.length;
    const before = await file.snapshot();
    let renewals = 0;
    page.on("response", r => {
      if (r.url().endsWith("/slide-lock") && r.request().method() === "PUT" && r.ok()) renewals++;
    });
    await notes(page).focus();
    await expect.poll(count).toBe(1);
    await expect.poll(() => renewals, { timeout: 24000, intervals: [1000] }).toBeGreaterThanOrEqual(5);
    expect(await count()).toBe(1);
    await page.context().setOffline(true);
    await expect.poll(count, { timeout: 21000, intervals: [1000] }).toBe(0);
    expect(await file.snapshot()).toEqual(before);
  } finally { await page.context().setOffline(false); await file.remove(); }
});

test("头像尚未更新时抢先尝试进入同一文本框，只允许持锁人输入", async ({ page, request, browser }) => {
  const file = await insertFixture(request, page, "presentation");
  const peer = await browser.newPage(actorSession(actorHeaders("design-02")));
  try {
    await file.commit(() => start(page, "创建首张幻灯片").click());
    await file.commit(() => start(page, "文本框").click());
    const url = root + file.id;
    expect((await request.put(url + "/collaborators/design-02", { data: { role: "editor" } })).ok()).toBeTruthy();
    await expect.poll(async () => (await (await request.get(url + "/presence")).json()).slideLocks).toEqual([]);
    await peer.route("**/presence", route => route.abort());
    await peer.goto("/?doc=" + file.id + "&shared=1");
    await expect(textNode(peer)).toBeVisible();
    const before = await file.snapshot();
    await textNode(page).dblclick();
    await expect(page.getByLabel("编辑文本对象")).toBeVisible();
    const denied = peer.waitForResponse(r => r.url().endsWith("/slide-lock") && r.status() === 423);
    await textNode(peer).dblclick();
    expect((await (await denied).json()).code).toBe("slide_locked");
    await expect(peer.getByLabel("编辑文本对象")).toHaveCount(0);
    await expect(peer.getByText("该页正在由其他协作者编辑，请稍后重试")).toBeVisible();
    await page.getByLabel("编辑文本对象").press("Escape");
    await expect.poll(async () => (await (await request.get(url + "/presence")).json()).slideLocks).toEqual([]);
    await textNode(peer).dblclick();
    await expect(peer.getByLabel("编辑文本对象")).toBeVisible();
    await peer.getByLabel("编辑文本对象").press("Escape");
    expect(await file.snapshot()).toEqual(before);
  } finally { await peer.close(); await file.remove(); }
});
