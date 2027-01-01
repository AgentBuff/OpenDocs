import { expect, test, type Locator, type Page } from "@playwright/test";
import { sheetHeaders, sheetSession } from "./support/sheetIdentity.js";
import { blockMenuTrigger } from "./support/selectors.js";
import { insertFixture } from "./support/insertFixture.js";
import { openDocument } from "./support/fixtures.js";

test.skip(!process.env.SHEET_TEST_KEY, "需要签名身份及当前版本的预览接口");
const root = "/api/artifacts";

async function loaded(image: Locator) {
  await expect.poll(() => image.evaluate((el: HTMLImageElement) => el.naturalWidth)).toBeGreaterThan(0);
  await expect(image).toHaveAttribute("src", /^blob:/);
  return (await image.getAttribute("src"))!;
}
async function released(page: Page, previous: string) {
  await expect.poll(() => page.evaluate(src => fetch(src).then(() => false, () => true), previous)).toBe(true);
}

test("只读脑图切换禁止复制和撤权时释放旧预览，未登录与其他租户不能取图", async ({ browser, page, request, playwright, baseURL }) => {
  const { id } = await insertFixture(request, page, "mindmap");
  const url = root + "/" + id;
  const grant = url + "/collaborators/reader";
  const preview = url + "/projection/mindmapPreview";
  const anonymous = await playwright.request.newContext({ baseURL, extraHTTPHeaders: {} });
  // No context-wide Authorization header. The application must authorize the image fetch itself.
  const peer = await browser.newPage(sheetSession("reader"));
  const image = peer.locator(".space-map img");
  const focus = () => peer.evaluate(() => window.dispatchEvent(new Event("focus")));
  try {
    expect((await request.put(grant, { data: { role: "viewer" } })).status()).toBe(204);
    expect((await anonymous.get(preview)).status()).toBe(401);
    expect((await anonymous.get(preview, { headers: { "x-oo-user": "dev-user" } })).status()).toBe(401);
    expect([403, 404]).toContain((await request.get(preview, { headers: sheetHeaders("reader", { tid: "other-office" }) })).status());
    await peer.goto("/?doc=" + id + "&shared=1");
    await expect(peer.locator(".space-map__preview button").first()).toBeVisible();
    const ordinary = await loaded(image);
    const security = await (await request.get(url + "/security")).json();
    const received = peer.waitForResponse(r => r.url().endsWith(preview) && r.status() === 200);
    expect((await request.put(url + "/security", { data: { ...security, allowCopy: false } })).ok()).toBeTruthy();
    await focus();
    const response = await received;
    expect(response.headers()["cache-control"]).toContain("no-store");
    await released(peer, ordinary);
    const protectedImage = await loaded(image);
    expect(protectedImage).not.toBe(ordinary);
    expect((await request.get(url + "/export/svg", { headers: sheetHeaders("reader") })).status()).toBe(403);
    expect((await request.delete(grant)).status()).toBe(204);
    await focus();
    await expect(peer.locator(".viewer-error")).toBeVisible();
    await expect(image).toHaveCount(0);
    await released(peer, protectedImage);
    expect([403, 404]).toContain((await request.get(preview, { headers: sheetHeaders("reader") })).status());
  } finally {
    await peer.close();
    await anonymous.dispose();
    await request.delete(url);
  }
});

test("文档演示模式使用登录账号加载已保存图片，退出释放临时地址", async ({ browser, request }) => {
  const { id } = await (await request.post(root, { data: { kind: "document", title: "演示配图" } })).json();
  const page = await browser.newPage(sheetSession("dev-user"));
  try {
    await openDocument(page, id);
    const buffer = await page.screenshot({ clip: { x: 0, y: 0, width: 240, height: 120 } });
    await blockMenuTrigger(page, "插入块").click();
    const menu = page.getByRole("menu", { name: "块菜单" });
    await menu.getByRole("menuitem", { name: "图片", exact: true }).click();
    const saved = page.waitForResponse(r => r.url().endsWith("/transactions") && r.request().method() === "POST");
    await menu.getByLabel("在此处上传图片", { exact: true }).setInputFiles({ name: "样本.png", mimeType: "image/png", buffer });
    expect((await saved).ok()).toBeTruthy();
    await page.reload();
    await expect(page.locator(".block-image__frame img").first()).toBeVisible();
    await page.locator(".editor__topbar").getByRole("button", { name: "开始演示", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "文档演示模式" });
    await dialog.getByRole("button", { name: /下一页/ }).click();
    const src = await loaded(dialog.locator(".doc-present__image"));
    await dialog.getByRole("button", { name: /退出演示/ }).click();
    await released(page, src);
  } finally {
    await page.close();
    await request.delete(root + "/" + id);
  }
});
