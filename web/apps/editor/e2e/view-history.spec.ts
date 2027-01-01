import { actorHeaders, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { expect, test, type Page } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";
import { deleteFixture } from "./support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const editors = { document: "文档", spreadsheet: "表格", presentation: "幻灯片", mindmap: "思维导图", whiteboard: "白板" };
async function openTrackedPage(page: Page, id: string, shared = false) {
  const sent = page.waitForResponse((r) => r.url().endsWith("/" + id + "/views") && r.request().method() === "POST", {
    timeout: 10000,
  });
  await page.goto("/?doc=" + id + (shared ? "&shared=1" : ""));
  expect((await sent).status()).toBe(204);
}

for (const [kind, editor] of Object.entries(editors)) {
  test(editor + "浏览记录由所有者开启，分页、关闭和清空不改变修订", async ({ page, request, browser }) => {
    const created = await request.post(base, { data: { kind, title: "浏览记录测试" } });
    expect(created.ok()).toBeTruthy();
    const { id, version } = await created.json();
    const url = base + "/" + id;
    const read = async () => await (await request.get(url + "/views")).json();
    const snapshot = async () => await (await request.get(url + "/snapshot")).json();
    const before = await snapshot();
    const reader = await browser.newPage();
    try {
      await openTrackedPage(page, id);
      await page
        .getByRole("button", { name: ["spreadsheet", "presentation"].includes(kind) ? "文件" : "文件菜单", exact: true })
        .click();
      await page.getByRole("menuitem", { name: "历史版本", exact: true }).click();
      const drawer = page.getByRole(kind === "document" ? "complementary" : "dialog", { name: "历史版本" });
      const click = (name: string) => drawer.getByRole("button", { name, exact: true }).click();
      await click("浏览记录");
      const views = drawer.getByRole("region", { name: "浏览记录" });
      await expect(views).toContainText("暂无浏览记录");
      expect(await read()).toMatchObject({ total: 0, viewers: 0, enabled: false });
      await click("开启记录");
      await expect(views.getByRole("button", { name: "关闭记录" })).toBeEnabled();
      await openTrackedPage(reader, id);
      await click("刷新记录");
      const entries = views.getByRole("listitem");
      await expect(entries).toHaveCount(1);
      await expect(entries).toContainText("dev-user");
      await expect(views).toContainText("浏览人数 1");
      await expect(entries.locator("time")).toHaveAttribute("datetime", /^\d{4}-\d{2}-\d{2}T/);
      if (kind === "document") {
        const user = "read-only-user";
        expect((await request.put(url + "/collaborators/" + user, { data: { role: "viewer" } })).ok()).toBeTruthy();
        await signInAs(reader, actorHeaders(user));
        await openTrackedPage(reader, id, true);
        await expect(reader.getByRole("article", { name: "文档正文" })).toBeVisible();
        await click("刷新记录");
        await expect(entries).toHaveCount(2);
        await expect(entries.first()).toContainText(user);
        await expect(views).toContainText("浏览人数 2");
        expect((await reader.request.get(url + "/views", { headers: actorHeaders(user) })).status()).toBe(403);
      }
      const visits = kind === "document" ? 2 : 1;
      for (let i = visits; i < 21; i++)
        expect((await request.post(url + "/views", { data: { visitId: randomUUID() } })).status()).toBe(204);
      await click("刷新记录");
      await expect(entries).toHaveCount(20);
      await expect(views).toContainText("浏览量 21");
      await click("加载更多");
      await expect(entries).toHaveCount(21);
      await expect(views.getByRole("button", { name: "加载更多" })).toHaveCount(0);
      await click("关闭记录");
      await expect(views.getByRole("button", { name: "开启记录" })).toBeEnabled();
      await openTrackedPage(reader, id, kind === "document");
      expect(await read()).toMatchObject({ total: 21, viewers: visits, enabled: false });
      await click("清空记录");
      await click("取消");
      expect((await read()).total).toBe(21);
      await click("清空记录");
      await click("确认清空");
      await expect(views).toContainText("暂无浏览记录");
      expect(await read()).toMatchObject({ total: 0, viewers: 0, entries: [] });
      await click("返回修订记录");
      await expect(drawer.getByRole("listitem")).toHaveCount(1);
      expect(await snapshot()).toEqual(before);
      checkedControl(editor, "历史版本 · 筛选", "浏览记录");
      for (const label of ["开启记录", "返回修订记录", "刷新记录"]) checkedControl(editor, "历史版本 · 浏览记录", label);
      for (const label of ["关闭记录", "清空记录", "加载更多"]) checkedControl(editor, "历史版本 · 浏览明细", label);
      for (const label of ["取消", "确认清空"]) checkedControl(editor, "历史版本 · 清空浏览记录", label);
    } finally {
      await reader.close();
      await deleteFixture(request, { artifactId: id, revision: version });
    }
  });
}
