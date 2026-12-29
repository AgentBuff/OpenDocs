import { expect, test, type APIRequestContext } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

async function savedTitle(request: APIRequestContext, id: string) {
  const response = await request.get(`http://127.0.0.1:8788/api/artifacts/${id}`);
  expect(response.ok()).toBeTruthy();
  return (await response.json() as { title: string }).title;
}

test.describe("Document title persistence", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E original title"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("Enter saves a changed title and reload retains the committed value", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const title = page.getByRole("textbox", { name: "文档标题", exact: true });
    await title.fill("  新文档标题  "); await title.press("Enter");
    await expect.poll(() => savedTitle(request, fixture.artifactId)).toBe("新文档标题");
    await expect(title).toHaveValue("新文档标题");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload(); await expect(title).toHaveValue("新文档标题");
  });

  test("restores a title typed offline across refresh and syncs after reconnect", async ({ page, context, request }) => {
    page.on("dialog", dialog => void dialog.accept()); await openDocument(page, fixture.artifactId);
    await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
    await context.setOffline(true);
    const title = page.getByRole("textbox", { name: "文档标题", exact: true });
    await title.fill("离线标题草稿"); await page.reload(); await expect(title).toHaveValue("离线标题草稿");
    expect(await savedTitle(request, fixture.artifactId)).toBe("E2E original title");
    await context.setOffline(false); await expect.poll(() => savedTitle(request, fixture.artifactId)).toBe("离线标题草稿");
  });

  for (const choice of ["local", "remote"] as const) test(`preserves concurrent title versions until explicit ${choice} selection`, async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const title = page.getByRole("textbox", { name: "文档标题", exact: true }); await title.fill("my title");
    const remote = await request.patch(`http://127.0.0.1:8788/api/artifacts/${fixture.artifactId}`, { data: { title: "remote title", expectedTitle: "E2E original title" } }); expect(remote.ok()).toBeTruthy();
    await title.press("Enter"); const conflict = page.getByRole("region", { name: "标题冲突" });
    await expect(conflict).toContainText("my title"); await expect(conflict).toContainText("remote title");
    expect(await savedTitle(request, fixture.artifactId)).toBe("remote title");
    await conflict.getByRole("button", { name: choice === "local" ? "保留本地标题" : "采用远端标题" }).click();
    if (choice === "local") await page.getByRole("button", { name: "重试保存标题", exact: true }).click();
    await expect.poll(() => savedTitle(request, fixture.artifactId)).toBe(choice === "local" ? "my title" : "remote title");
    await page.reload(); await expect(title).toHaveValue(choice === "local" ? "my title" : "remote title");
  });

  test("a failed rename retains the draft and a visible retry persists it", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    let fail = true;
    await page.route(`**/api/artifacts/${fixture.artifactId}`, async route => {
      if (route.request().method() === "PATCH" && fail) {
        fail = false; await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ error: "temporarily unavailable" }) });
      } else await route.continue();
    });
    const title = page.getByRole("textbox", { name: "文档标题", exact: true });
    await title.fill("保留的标题草稿"); await title.press("Enter");
    await expect(page.getByRole("alert")).toContainText("标题保存失败，草稿已保留");
    await expect(title).toHaveValue("保留的标题草稿");
    expect(await savedTitle(request, fixture.artifactId)).toBe("E2E original title");
    await expect(page.locator(".editor__status")).toHaveText("有未保存的更改");
    await page.getByRole("button", { name: "重试保存标题", exact: true }).click();
    await expect.poll(() => savedTitle(request, fixture.artifactId)).toBe("保留的标题草稿");
    await expect(page.getByRole("alert")).toHaveCount(0);
    await page.reload(); await expect(title).toHaveValue("保留的标题草稿");
  });

  test("an older pending rename cannot overwrite the later submitted draft", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    let release = () => {}; let received = () => {};
    const blocked = new Promise<void>(resolve => { release = resolve; });
    const firstRequest = new Promise<void>(resolve => { received = resolve; });
    const titles: string[] = [];
    await page.route(`**/api/artifacts/${fixture.artifactId}`, async route => {
      if (route.request().method() === "PATCH") {
        titles.push((route.request().postDataJSON() as { title: string }).title);
        if (titles.length === 1) { received(); await blocked; }
      }
      await route.continue();
    });
    try {
      const title = page.getByRole("textbox", { name: "文档标题", exact: true });
      await title.fill("first submitted title"); await title.press("Enter"); await firstRequest;
      await title.fill("latest submitted title"); await title.press("Enter");
      await expect(title).toHaveValue("latest submitted title");
      expect(titles).toEqual(["first submitted title"]);
      release();
      await expect.poll(() => savedTitle(request, fixture.artifactId)).toBe("latest submitted title");
      expect(titles).toEqual(["first submitted title", "latest submitted title"]);
      await expect(title).toHaveValue("latest submitted title");
      await page.reload(); await expect(title).toHaveValue("latest submitted title");
    } finally { release(); }
  });

  test("pending renames stay ordered after returning to the list and reopening the same document", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    let release = () => {}; let received = () => {};
    const blocked = new Promise<void>(resolve => { release = resolve; });
    const firstRequest = new Promise<void>(resolve => { received = resolve; });
    const titles: string[] = [];
    await page.route(`**/api/artifacts/${fixture.artifactId}`, async route => {
      if (route.request().method() === "PATCH") {
        titles.push((route.request().postDataJSON() as { title: string }).title);
        if (titles.length === 1) { received(); await blocked; }
      }
      await route.continue();
    });
    try {
      const title = page.getByRole("textbox", { name: "文档标题", exact: true });
      await title.fill("first instance pending title"); await title.press("Enter"); await firstRequest;
      await title.fill("first instance queued title"); await title.press("Enter");
      await page.getByRole("button", { name: "返回文档列表", exact: true }).click();
      await expect(title).toHaveCount(0);
      await page.locator(".table__body .row--document").filter({ hasText: "E2E original title" }).filter({ hasText: fixture.artifactId.slice(0, 12) }).click();
      await expect(title).toHaveValue("first instance queued title");
      await expect(page.locator(".editor__status")).toHaveText("正在保存…");
      await title.fill("reopened latest title"); await title.press("Enter");
      expect(titles).toEqual(["first instance pending title"]);
      release();
      await expect.poll(() => savedTitle(request, fixture.artifactId)).toBe("reopened latest title");
      expect(titles).toEqual(["first instance pending title", "first instance queued title", "reopened latest title"]);
      await expect(title).toHaveValue("reopened latest title");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      await page.reload(); await expect(title).toHaveValue("reopened latest title");
    } finally { release(); }
  });

  test("a pending title does not block another artifact and refreshes on reopening without another edit", async ({ page, request }) => {
    const other = await createDocumentFixture(request, "E2E independent title");
    let release = () => {}; let received = () => {};
    const blocked = new Promise<void>(resolve => { release = resolve; });
    const firstRequest = new Promise<void>(resolve => { received = resolve; });
    await page.route(`**/api/artifacts/${fixture.artifactId}`, async route => {
      if (route.request().method() === "PATCH") { received(); await blocked; }
      await route.continue();
    });
    try {
      await openDocument(page, fixture.artifactId);
      const title = page.getByRole("textbox", { name: "文档标题", exact: true });
      await title.fill("delayed committed title"); await title.press("Enter"); await firstRequest;
      await page.getByRole("button", { name: "返回文档列表", exact: true }).click();
      await page.locator(".table__body .row--document").filter({ hasText: "E2E independent title" }).filter({ hasText: other.artifactId.slice(0, 12) }).click();
      await title.fill("independent saved title"); await title.press("Enter");
      await expect.poll(() => savedTitle(request, other.artifactId)).toBe("independent saved title");
      expect(await savedTitle(request, fixture.artifactId)).toBe("E2E original title");
      await page.getByRole("button", { name: "返回文档列表", exact: true }).click();
      await page.locator(".table__body .row--document").filter({ hasText: "E2E original title" }).filter({ hasText: fixture.artifactId.slice(0, 12) }).click();
      await expect(title).toHaveValue("delayed committed title");
      await expect(page.locator(".editor__status")).toHaveText("正在保存…");
      release();
      await expect(title).toHaveValue("delayed committed title");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      expect(await savedTitle(request, other.artifactId)).toBe("independent saved title");
      await page.reload(); await expect(title).toHaveValue("delayed committed title");
    } finally { release(); await deleteFixture(request, other); }
  });
});
