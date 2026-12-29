import { expect, test } from "@playwright/test";
import { checkedControl } from "../support/toolbarChecks.js";
import { deleteFixture, readArtifactRevision } from "../support/fixtures.js";

test.describe("Spreadsheet input integrity", () => {
  let artifactId: string;
  test.beforeEach(async ({ request }) => {
    const response = await request.post("http://127.0.0.1:8788/api/artifacts", {
      data: { kind: "spreadsheet", title: "E2E spreadsheet input integrity" },
    });
    expect(response.ok()).toBeTruthy();
    artifactId = (await response.json() as { id: string }).id;
  });
  test.afterEach(async ({ request }) => {
    await deleteFixture(request, { artifactId, revision: 1 });
  });

  test("selecting a new range during a pending save keeps the next toolbar action on that range", async ({ page, request }) => {
    await page.goto(`/?doc=${artifactId}`);
    await page.locator("[data-cell='0:0']").click();
    const version = await readArtifactRevision(request, artifactId);
    let release!: () => void;
    const barrier = new Promise<void>(resolve => { release = resolve; });
    await page.route("**/transactions", async route => {
      await barrier;
      await route.continue();
    }, { times: 1 });
    try {
      const formula = page.getByRole("textbox", { name: "公式栏" });
      await formula.fill("保留原值");
      await formula.press("Enter");
      await expect(page.locator(".ss__status")).toContainText("正在保存");
      await page.locator("[data-cell='0:1']").click();
      await page.locator("[data-cell='1:1']").click({ modifiers: ["Shift"] });
      await expect(page.getByText("选区 B1:B2", { exact: true })).toBeVisible();
      expect(await readArtifactRevision(request, artifactId)).toBe(version);
    } finally {
      release();
    }
    await expect(page.locator(".ss__status")).toContainText("已同步");
    await expect(page.getByText("选区 B1:B2", { exact: true })).toBeVisible();
    await page.getByRole("button", { name: "加粗", exact: true }).click();
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(version + 2);
    await page.reload();
    await expect(page.locator("[data-cell='0:0']")).toHaveText("保留原值");
    await expect(page.locator("[data-cell='0:0']")).not.toHaveCSS("font-weight", "700");
    for (const row of [0, 1]) await expect(page.locator(`[data-cell='${row}:1']`)).toHaveCSS("font-weight", "700");
    checkedControl("表格", "公式栏", "公式栏");
    checkedControl("表格", "开始", "加粗");
  });

  test("formula bar edits persist and Escape cancels the draft", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await a1.click();
    const formula = page.getByRole("textbox", { name: "公式栏" });
    await formula.fill("=SUM(3,4)");
    await expect(formula).toHaveValue("=SUM(3,4)");
    await formula.press("Enter");
    await expect(a1).toHaveText("7");
    await expect(page.locator("input.ss-grid__editor")).toHaveCount(0);
    await formula.fill("abandoned");
    await formula.press("Escape");
    await expect(formula).toHaveValue("=SUM(3,4)");
    await page.reload();
    await expect(a1).toHaveText("7");
    await a1.click();
    await expect(formula).toHaveValue("=SUM(3,4)");
  });

  test("keyboard cut retains source when the system clipboard rejects the write", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await a1.dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill("source must survive");
    await editor.press("Enter");
    await expect(a1).toHaveText("source must survive");
    await page.evaluate(() => Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: async () => { throw new Error("clipboard unavailable"); },
    } }));
    await a1.click();
    await page.keyboard.press("ControlOrMeta+x");
    await expect(page.getByText("无法写入系统剪贴板，仍可在当前表格内粘贴", { exact: true })).toBeVisible();
    await expect(a1).toHaveText("source must survive");
    await page.reload();
    await expect(a1).toHaveText("source must survive");
  });

  test("toolbar cut preserves the source and allows local paste when system write is denied", async ({ page, request }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await a1.dblclick();
    await page.locator("input.ss-grid__editor").fill("local copy");
    await page.locator("input.ss-grid__editor").press("Enter");
    await expect(a1).toHaveText("local copy");
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(2);
    await page.evaluate(() => Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: async () => { throw new Error("denied"); },
      readText: async () => "unrelated old text",
    } }));
    await a1.click();
    await page.getByRole("button", { name: "剪切", exact: true }).click();
    await expect(page.getByText("无法写入系统剪贴板，仍可在当前表格内粘贴", { exact: true })).toBeVisible();
    await page.locator("[data-cell='0:1']").click();
    await page.getByRole("button", { name: "粘贴", exact: true }).click();
    await expect(page.locator("[data-cell='0:1']")).toHaveText("local copy");
    await expect(a1).toHaveText("local copy");
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(3);
  });

  test("a delayed context-menu cut cannot clear cells after the selection changes", async ({ page, request }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await a1.dblclick();
    await page.locator("input.ss-grid__editor").fill("keep this");
    await page.locator("input.ss-grid__editor").press("Enter");
    await expect(a1).toHaveText("keep this");
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(2);
    await page.evaluate(() => Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      writeText: (text: string) => new Promise<void>(resolve => {
        window.addEventListener("finish-copy", () => resolve(), { once: true });
        document.body.dataset.pendingCopy = text;
      }),
    } }));
    await a1.click({ button: "right" });
    await page.getByRole("menuitem", { name: "剪切", exact: true }).click();
    await expect(page.locator("body")).toHaveAttribute("data-pending-copy", "keep this");
    await page.locator("[data-cell='0:1']").click();
    await page.evaluate(() => window.dispatchEvent(new Event("finish-copy")));
    await expect(page.getByText("选区或内容已变化，已复制原选区，未清除源单元格")).toBeVisible();
    await expect(a1).toHaveText("keep this");
    expect(await readArtifactRevision(request, artifactId)).toBe(2);
  });

  test("IME Enter does not commit an unfinished cell composition", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    await page.locator("[data-cell='0:0']").dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill("拼音候选");
    await editor.dispatchEvent("keydown", { key: "Enter", code: "Enter", isComposing: true, keyCode: 229, bubbles: true, cancelable: true });
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue("拼音候选");
    await editor.press("Enter");
    await expect(page.locator("[data-cell='0:0']")).toHaveText("拼音候选");
  });

  test("formula bar blur commits to its captured cell and can be undone", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    const b1 = page.locator("[data-cell='0:1']");
    await a1.click();
    await page.getByRole("textbox", { name: "公式栏" }).fill("blur saved");
    await b1.click();
    await expect(a1).toHaveText("blur saved");
    await expect(b1).toHaveText("");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(a1).toHaveText("");
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect(a1).toHaveText("blur saved");
  });

  test("a delayed clipboard read cannot paste into a stale or newly selected cell", async ({ page, request }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    const b1 = page.locator("[data-cell='0:1']");
    await a1.click();
    await page.evaluate(() => Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
      readText: () => new Promise<string>(resolve => {
        window.addEventListener("finish-read", () => resolve("stale"), { once: true });
        document.body.dataset.pendingRead = "1";
      }),
    } }));
    await page.keyboard.press("ControlOrMeta+v");
    await expect(page.locator("body")).toHaveAttribute("data-pending-read", "1");
    await b1.click();
    await page.evaluate(() => window.dispatchEvent(new Event("finish-read")));
    await expect(page.getByText("选区或内容已变化，请重新选择粘贴位置")).toBeVisible();
    await expect(a1).toHaveText("");
    await expect(b1).toHaveText("");
    expect(await readArtifactRevision(request, artifactId)).toBe(1);
  });

  test("keyboard cut and paste survive delayed acknowledgements of the preceding edit", async ({ page, request }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    const b1 = page.locator("[data-cell='0:1']");
    await a1.dblclick();
    await page.evaluate(() => {
      let buffer = "";
      Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
        writeText: async (value: string) => { buffer = value; document.body.dataset.written = value; },
        readText: async () => { document.body.dataset.read = buffer; return buffer; },
      } });
    });
    let confirmEdit!: () => void;
    let confirmClear!: () => void;
    const barriers = [
      new Promise<void>(resolve => { confirmEdit = resolve; }),
      new Promise<void>(resolve => { confirmClear = resolve; }),
    ];
    await page.route("**/transactions", async route => {
      await barriers.shift();
      await route.continue();
    }, { times: 2 });
    try {
      const editor = page.locator("input.ss-grid__editor");
      await editor.fill("move once");
      await editor.press("Enter");
      await expect(a1).toHaveText("move once");
      await expect(page.locator(".ss__status")).toContainText("正在保存");
      await a1.click();
      await page.keyboard.press("ControlOrMeta+x");
      await expect(page.locator("body")).toHaveAttribute("data-written", "move once");
      expect(await readArtifactRevision(request, artifactId)).toBe(1);
      confirmEdit();
      await expect(a1).toHaveText("");
      await b1.click();
      await page.keyboard.press("ControlOrMeta+v");
      await expect(page.locator("body")).toHaveAttribute("data-read", "move once");
      expect(await readArtifactRevision(request, artifactId)).toBe(2);
      confirmClear();
      await expect(b1).toHaveText("move once");
      await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(4);
      await page.reload();
      await expect(a1).toHaveText("");
      await expect(b1).toHaveText("move once");
    } finally {
      confirmEdit();
      confirmClear();
    }
  });

  test("successful keyboard cut can paste the copied value into another cell", async ({ page, context, baseURL }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"], { origin: baseURL });
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    const b1 = page.locator("[data-cell='0:1']");
    await a1.dblclick();
    await page.locator("input.ss-grid__editor").fill("move me");
    await page.locator("input.ss-grid__editor").press("Enter");
    await expect(a1).toHaveText("move me");
    await a1.click();
    await page.keyboard.press("ControlOrMeta+x");
    await expect(a1).toHaveText("");
    await b1.click();
    await page.keyboard.press("ControlOrMeta+v");
    await expect(b1).toHaveText("move me");
    await page.reload();
    await expect(a1).toHaveText("");
    await expect(b1).toHaveText("move me");
  });

  test("grid undo waits for the pending save and redo uses persisted history", async ({ page, request }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    const initial = await readArtifactRevision(request, artifactId);
    let release!: () => void;
    const barrier = new Promise<void>(resolve => { release = resolve; });
    await page.route("**/transactions", async route => {
      await barrier;
      await route.continue();
    }, { times: 1 });
    try {
      await a1.dblclick();
      await page.locator("input.ss-grid__editor").fill("history value");
      await page.locator("input.ss-grid__editor").press("Enter");
      await expect(a1).toHaveText("history value");
      await expect(page.locator(".ss__status")).toContainText("正在保存");
      await a1.click();
      await page.keyboard.press("ControlOrMeta+z");
      expect(await readArtifactRevision(request, artifactId)).toBe(initial);
    } finally { release(); }
    await expect(a1).toHaveText("");
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(initial + 2);
    await expect(page.getByRole("button", { name: "重做", exact: true })).toBeEnabled();
    await page.keyboard.press("ControlOrMeta+Shift+z");
    await expect(a1).toHaveText("history value");
    await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(initial + 3);
    await page.reload();
    await expect(a1).toHaveText("history value");
  });

  for (const [entry, mode] of [
    ["formula", "automatic"], ["grid", "automatic"], ["formula", "manual"], ["grid", "manual"],
  ] as const) {
    test(`${entry} input is durably accepted during a service outage and syncs after reload (${mode})`, async ({ page, request }) => {
      const revision = await readArtifactRevision(request, artifactId);
      await page.goto(`/?doc=${artifactId}`);
      const a1 = page.locator("[data-cell='0:0']");
      await a1.click();
      if (entry === "grid") await a1.dblclick();
      const editor = entry === "grid" ? page.locator("input.ss-grid__editor") : page.getByRole("textbox", { name: "公式栏" });
      await editor.fill("recoverable cell input");
      let unavailable = true;
      await page.route("**/transactions", async route => {
        if (unavailable) {
          await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "temporary save failure" }) });
        } else await route.continue();
      });
      await editor.press("Enter");
      await expect(a1).toHaveText("recoverable cell input");
      await expect(page.locator("[aria-label=离线同步]")).toContainText("已保存在本机");
      await expect(page.locator(".ss__status")).toHaveText("离线 · 1 项待同步");
      page.on("dialog", dialog => void dialog.accept());
      expect(await readArtifactRevision(request, artifactId)).toBe(revision);
      unavailable = mode === "manual";
      const replay = page.waitForResponse(response => response.request().method() === "POST" &&
        new URL(response.url()).pathname === `/api/artifacts/${artifactId}/transactions`);
      await page.reload();
      await expect(a1).toHaveText("recoverable cell input");
      if (mode === "manual") {
        // The optimistic cell renders before the automatic retry has completed.
        expect((await replay).status()).toBe(503);
        const retry = page.getByRole("button", { name: "重试同步" });
        await expect(retry).toBeEnabled();
        expect(await readArtifactRevision(request, artifactId)).toBe(revision);
        unavailable = false;
        await retry.click();
      } else {
        expect((await replay).ok()).toBeTruthy();
      }
      await expect.poll(() => readArtifactRevision(request, artifactId)).toBe(revision + 1);
      await expect(page.locator("[aria-label=离线同步]")).toHaveCount(0);
      await expect(page.locator(".ss__status")).toHaveText(`已同步 · revision ${revision + 1}`);
      await page.reload();
      await expect(a1).toHaveText("recoverable cell input");
    });
  }
});
