import { expect, test } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";

test("whiteboard keeps failed text drafts across selection changes and retries them", async ({ page, context, request }) => {
  page.on("dialog", dialog => { void dialog.accept(); });
  const response = await request.post("http://127.0.0.1:8788/api/artifacts", { data: { kind: "whiteboard", title: "E2E whiteboard failed draft" } });
  expect(response.ok()).toBeTruthy();
  const artifactId = (await response.json() as { id: string }).id;
  const read = async () => {
    const snapshot = await request.get(`http://127.0.0.1:8788/api/artifacts/${artifactId}/snapshot`);
    expect(snapshot.ok()).toBeTruthy();
    return await snapshot.json() as { artifact: { revision: number; payload: { data: unknown } } };
  };
  try {
    await page.goto(`/?doc=${artifactId}`);
    await page.getByRole("button", { name: "文本 (T)", exact: true }).click();
    await page.getByLabel("白板画布", { exact: true }).click();
    const editor = page.getByRole("textbox", { name: "白板文字" });
    await expect(editor).toBeVisible();
    await expect.poll(async () => (await read()).artifact.payload.data).toMatchObject({
      elements: [{ typeId: "whiteboard.text", attrs: { text: "" } }],
    });
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    const before = await read();
    const transactionIds: string[] = [];
    let failWrites = true, rejected = 0;
    await context.route("**/transactions", async route => {
      const body = route.request().postDataJSON() as { transactionId: string; commands: Array<{ typeId: string }> };
      if (body.commands.some(command => command.typeId === "whiteboard.updateElement")) {
        transactionIds.push(body.transactionId);
        if (failWrites) {
          rejected += 1;
          await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "temporary save failure" }) });
          return;
        }
      }
      await route.continue();
    });
    await editor.fill("draft survives save failure");
    await editor.blur();
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    expect(rejected).toBeGreaterThan(0);
    expect(await read()).toEqual(before);
    await expect(page.locator(".wb-text-box__body")).toHaveText("draft survives save failure");
    await page.locator(".wb-canvas").click({ position: { x: 12, y: 12 } });
    await page.locator(".wb-node--text").dblclick();
    await expect(editor).toHaveValue("draft survives save failure");
    await editor.blur();
    const attemptsBeforeReload = rejected;
    await page.reload();
    await expect(page.locator(".wb-node--text")).toContainText("draft survives save failure");
    await expect.poll(() => rejected).toBeGreaterThan(attemptsBeforeReload);
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    expect(await read()).toEqual(before);
    expect(new Set(transactionIds).size).toBe(1);
    // Keep the handler installed while a request is in flight. Automatic retry
    // may finish before a manual retry button can be clicked after recovery.
    failWrites = false;
    await expect.poll(async () => JSON.stringify((await read()).artifact.payload.data)).toContain("draft survives save failure");
    await expect(page.locator(".wb-studio header")).toContainText("已同步");
    expect((await read()).artifact.revision).toBe(before.artifact.revision + 1);
    expect(new Set(transactionIds).size).toBe(1);
    await page.reload();
    await expect(page.locator(".wb-node--text")).toContainText("draft survives save failure");
  } finally {
    await deleteFixture(request, { artifactId, revision: 1 });
  }
});

test("deleting a text object also discards its pending draft", async ({ page, context, request }) => {
  page.on("dialog", dialog => { void dialog.accept(); });
  const response = await request.post("http://127.0.0.1:8788/api/artifacts", { data: { kind: "whiteboard", title: "E2E discard deleted draft" } });
  expect(response.ok()).toBeTruthy();
  const artifactId = (await response.json() as { id: string }).id;
  const read = async () => {
    const snapshot = await request.get(`http://127.0.0.1:8788/api/artifacts/${artifactId}/snapshot`);
    expect(snapshot.ok()).toBeTruthy();
    return await snapshot.json() as { artifact: { revision: number; payload: { data: { elements: unknown[] } } } };
  };
  try {
    await page.goto(`/?doc=${artifactId}`);
    await page.getByRole("button", { name: "文本 (T)", exact: true }).click();
    await page.getByLabel("白板画布", { exact: true }).click();
    const editor = page.getByRole("textbox", { name: "白板文字" });
    await expect.poll(async () => (await read()).artifact.payload.data.elements.length).toBe(1);
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    const before = await read();
    let failWrites = true, rejected = 0;
    await context.route("**/transactions", async route => {
      const body = route.request().postDataJSON() as { commands: Array<{ typeId: string }> };
      if (failWrites && body.commands.some(command => command.typeId === "whiteboard.updateElement")) {
        rejected += 1;
        await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "temporary save failure" }) });
      } else await route.continue();
    });
    await editor.fill("discard with object");
    await editor.blur();
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    expect(rejected).toBeGreaterThan(0);
    await expect(page.locator(".wb-text-box__body")).toHaveText("discard with object");
    await page.getByRole("button", { name: "删除", exact: true }).click();
    await expect(page.locator(".wb-node--text")).toHaveCount(0);
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    expect(await read()).toEqual(before);
    failWrites = false;
    await expect.poll(async () => (await read()).artifact.payload.data.elements.length).toBe(0);
    await expect(page.locator(".wb-studio header")).toContainText("已同步");
    expect((await read()).artifact.revision).toBe(before.artifact.revision + 2);
    await page.getByRole("button", { name: "所有文件", exact: true }).click();
    await expect(page.locator(".wb-studio")).toHaveCount(0);
    await page.goto(`/?doc=${artifactId}`);
    await expect(page.locator(".wb-studio header")).toContainText("已同步");
    await expect(page.locator(".wb-node--text")).toHaveCount(0);
  } finally { await deleteFixture(request, { artifactId, revision: 1 }); }
});
