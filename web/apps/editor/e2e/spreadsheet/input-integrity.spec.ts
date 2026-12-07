import { expect, test } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";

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

  test("successful keyboard cut can paste the copied value into another cell", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"], { origin: "http://127.0.0.1:5175" });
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

  test("grid undo and redo shortcuts use the persisted transaction history", async ({ page }) => {
    await page.goto(`/?doc=${artifactId}`);
    const a1 = page.locator("[data-cell='0:0']");
    await a1.dblclick();
    await page.locator("input.ss-grid__editor").fill("history value");
    await page.locator("input.ss-grid__editor").press("Enter");
    await expect(a1).toHaveText("history value");
    await a1.click();
    await page.keyboard.press("ControlOrMeta+z");
    await expect(a1).toHaveText("");
    await page.keyboard.press("ControlOrMeta+Shift+z");
    await expect(a1).toHaveText("history value");
    await page.reload();
    await expect(a1).toHaveText("history value");
  });

  for (const entry of ["formula", "grid"] as const) {
    test(`${entry} input is durably accepted during a service outage and syncs after reload`, async ({ page }) => {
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
      page.on("dialog", dialog => void dialog.accept());
      await page.reload();
      await expect(a1).toHaveText("recoverable cell input");
      unavailable = false;
      await page.getByRole("button", { name: "重试同步" }).click();
      await expect(page.locator("[aria-label=离线同步]")).toHaveCount(0);
      await page.reload();
      await expect(a1).toHaveText("recoverable cell input");
    });
  }
});
