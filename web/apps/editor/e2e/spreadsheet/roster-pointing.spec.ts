import { expect, test } from "@playwright/test";
import { sheetSession } from "../support/sheetIdentity.js";
import { readArtifactRevision } from "../support/fixtures.js";

test("管理员撤回正在点选公式的行，鼠标松开后清空草稿和引用框，不回写也不在重新授权后恢复", async ({ request, browser, baseURL }) => {
  const root = "http://127.0.0.1:8788/api/artifacts";
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "拖选期间收回权限" } });
  const { id } = await created.json();
  const url = root + "/" + id;
  const writer = sheetSession("writer");
  writer.storageState.origins[0].origin = new URL(baseURL!).origin;
  const editor = await browser.newPage(writer);
  const cell = (column: number) => editor.locator('[data-cell="1:' + column + '"]');
  const input = editor.locator(".ss-grid__editor");
  const bar = editor.getByRole("textbox", { name: "公式栏" });
  const assign = async (expectedVersion: number, enabled: boolean) => {
    const response = await request.patch(url + "/spreadsheet-protections", { data: {
      sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedVersion,
      expectedRevision: 1, assignments: enabled ? [{ row: 1, userId: "writer" }] : [],
    } });
    expect(response.status(), await response.text()).toBe(200);
  };
  try {
    expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).status()).toBe(204);
    await assign(0, true);
    await editor.goto("./?doc=" + id);
    await cell(3).click();
    await editor.keyboard.press("=");
    await expect(input).toHaveValue("=");
    await editor.keyboard.type("42107+SUM(");
    await cell(1).hover();
    await editor.mouse.down();
    await cell(2).hover();
    await expect(input).toHaveValue("=42107+SUM(B2:C2");
    await expect(editor.locator(".is-referenced")).toHaveCount(2);
    await assign(1, false);
    await expect(cell(3)).toHaveAttribute("data-access", "hidden", { timeout: 15000 });
    await editor.mouse.up();
    await expect(input).toHaveCount(0);
    await expect(bar).toHaveValue("");
    await expect(editor.locator(".is-referenced, .ss-grid__reference")).toHaveCount(0);
    await assign(2, true);
    await expect(cell(3)).not.toHaveAttribute("data-access", "hidden", { timeout: 15000 });
    await cell(3).dblclick();
    await expect(input).toHaveValue("");
    await expect(bar).toHaveValue("");
    await input.press("Escape");
    expect(await readArtifactRevision(request, id)).toBe(1);
  } finally {
    await editor.close();
    await request.delete(url);
  }
});

test("拖动引用框跨过隐藏列时恢复原范围，取消后不写入", async ({ request, browser, baseURL }) => {
  const root = "http://127.0.0.1:8788/api/artifacts";
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "公式引用范围权限" } });
  const { id } = await created.json();
  const url = root + "/" + id;
  const writer = sheetSession("writer");
  writer.storageState.origins[0].origin = new URL(baseURL!).origin;
  const editor = await browser.newPage(writer);
  const cell = (key: string) => editor.locator('[data-cell="' + key + '"]');
  const bar = editor.getByRole("textbox", { name: "公式栏" });
  const moveTo = async (key: string) => {
    const box = (await cell(key).boundingBox())!;
    await editor.mouse.move(box.x + box.width / 2, box.y + box.height / 2, { steps: 4 });
  };
  try {
    expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).status()).toBe(204);
    const protect = await request.put(url + "/spreadsheet-protections", { data: {
      expectedRevision: 1, expectedVersion: 0,
      rules: [{ sheetId: "sheet-1", range: { startRow: 0, endRow: 5, startColumn: 2, endColumn: 2 },
        defaultAccess: "hidden", members: {} }],
    } });
    expect(protect.status(), await protect.text()).toBe(200);
    await editor.goto("./?doc=" + id);
    await expect(cell("3:2")).toHaveAttribute("data-access", "hidden");
    await cell("5:5").click();
    // A new reference must never silently shrink to the last visible cell.
    await bar.fill("=SUM(123,7)");
    await bar.evaluate((field: HTMLInputElement) => field.setSelectionRange(5, 8));
    await moveTo("0:0");
    await editor.mouse.down();
    await moveTo("3:1");
    await expect(bar).toHaveValue("=SUM(A1:B4,7)");
    await moveTo("3:2");
    await expect(bar).toHaveValue("=SUM(123,7)");
    await expect(editor.locator(".is-referenced")).toHaveCount(0);
    await moveTo("3:3");
    await expect(bar).toHaveValue("=SUM(123,7)");
    await moveTo("2:1");
    await expect(bar).toHaveValue("=SUM(A1:B3,7)");
    await moveTo("2:3");
    await editor.mouse.up();
    await expect(bar).toHaveValue("=SUM(123,7)");
    await expect(editor.getByText("引用范围包含不可见的单元格，已保留原公式")).toBeVisible();
    expect(await bar.evaluate((field: HTMLInputElement) => [field.selectionStart, field.selectionEnd])).toEqual([5, 8]);
    await expect(editor.locator(".ss-grid__reference")).toHaveCount(0);
    await bar.fill("=SUM(A1:B2,7)");
    await editor.locator('.ss-grid__reference [data-ref-grip="se"]').hover();
    await editor.mouse.down();
    await moveTo("3:1");
    await expect(bar).toHaveValue("=SUM(A1:B4,7)");
    await moveTo("3:3");
    await expect(bar).toHaveValue("=SUM(A1:B2,7)");
    await editor.mouse.up();
    await expect(bar).toBeFocused();
    await expect(editor.locator(".is-referenced")).toHaveCount(0);
    await expect(editor.locator(".ss-grid__reference")).toHaveCount(1);
    await expect(bar).toHaveValue("=SUM(A1:B2,7)");
    await bar.press("Escape");
    await expect(bar).toHaveValue("");
    expect(await readArtifactRevision(request, id)).toBe(1);
  } finally {
    await editor.close();
    await request.delete(url);
  }
});

for (const gap of [false, true]) test(gap
  ? "权限核对跨过撤回和重新分配，即使本人行相同也清空公式输入"
  : "改派他人行后断线，权限不变时仍可继续本人未提交的公式",
  async ({request, browser, baseURL}) => {
    const root = "http://127.0.0.1:8788/api/artifacts";
    const created = await request.post(root, {data: {kind: "spreadsheet", title: "核对名单期间的公式草稿"}});
    const {id} = await created.json();
    const url = root + "/" + id;
    const writer = sheetSession("writer");
    writer.storageState.origins[0].origin = new URL(baseURL!).origin;
    const editor = await browser.newPage(writer);
    const endpoint = "/spreadsheet-protections";
    const mine = {row: 1, userId: "writer"};
    const other = {row: 2, userId: "second"};
    const update = async (expectedVersion: number, assignments: typeof mine[]) => {
      const response = await request.patch(url + endpoint, {data: {
        sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedVersion, expectedRevision: 1, assignments,
      }});
      expect(response.status(), await response.text()).toBe(200);
    };
    const seen = (version: number) => editor.waitForResponse(async res =>
      res.url().endsWith(endpoint) && res.ok() && (await res.json()).version === version);
    const cell = editor.locator('[data-cell="1:3"]');
    const input = editor.locator(".ss-grid__editor");
    const bar = editor.getByRole("textbox", {name: "公式栏"});
    const resume = editor.getByRole("button", {name: "继续填写 D2"});
    const draft = "=72531+SUM(B2:C2)";
    let release!: () => void;
    const gate = new Promise<void>(resolve => { release = resolve; });
    try {
      for (const user of ["writer", "second"]) {
        expect((await request.put(url + "/collaborators/" + user, {data: {role: "editor"}})).status()).toBe(204);
      }
      await update(0, [mine]);
      await editor.goto("./?doc=" + id);
      await cell.dblclick();
      await input.fill(draft);
      await expect(editor.locator(".ss-grid__reference")).toHaveCount(1);
      if (gap) {
        // Both owner changes reach storage before the editor reads either policy.
        await editor.route("**" + endpoint, async route => { await gate; await route.continue(); });
        const refreshed = seen(3);
        await update(1, [other]);
        await expect(editor.locator(".ss-rechecking")).toHaveCount(1);
        await update(2, [mine]);
        release();
        await refreshed;
        await expect(editor.locator(".ss-rechecking")).toHaveCount(0);
        await expect(cell).not.toHaveAttribute("data-access", "hidden");
        await expect(input).toHaveCount(0);
        await expect(bar).toHaveValue("");
        await expect(resume).toHaveCount(0);
        await expect(editor.locator(".ss-grid__reference")).toHaveCount(0);
        await cell.dblclick();
        await expect(input).toHaveValue("");
      } else {
        const refreshed = seen(2);
        await update(1, [mine, other]);
        await refreshed;
        await expect(editor.locator(".ss-rechecking")).toHaveCount(0);
        await expect(input).toHaveValue(draft);
        await editor.context().setOffline(true);
        await expect(editor.locator(".ss-grid")).toHaveCount(0);
        await expect(editor.locator("body")).not.toContainText(draft);
        await editor.context().setOffline(false);
        await expect(cell).toBeVisible();
        await expect(resume).toBeVisible();
        await resume.click();
        await expect(input).toHaveValue(draft);
        await expect(bar).toHaveValue(draft);
      }
      await input.press("Escape");
      expect(await readArtifactRevision(request, id)).toBe(1);
      expect(await editor.evaluate(() => JSON.stringify([localStorage, sessionStorage]))).not.toContain("72531");
    } finally {
      release();
      await editor.close();
      await request.delete(url);
    }
  });

test("先填先得时他人先占用另一行保留草稿，占用正在填写的行则清空，不产生额外写入", async ({request, browser, baseURL}) => {
  const root = "http://127.0.0.1:8788/api/artifacts";
  const {id} = await (await request.post(root, {data: {kind: "spreadsheet", title: "同时领取空行"}})).json();
  const url = root + "/" + id;
  const open = async (user: string) => {
    expect((await request.put(url + "/collaborators/" + user, {data: {role: "editor"}})).status()).toBe(204);
    const options = sheetSession(user);
    options.storageState.origins[0].origin = new URL(baseURL!).origin;
    return browser.newPage(options);
  };
  const editor = await open("writer");
  const other = await open("second");
  const cell = (row: number) => editor.locator('[data-cell="' + row + ':3"]');
  const input = editor.locator(".ss-grid__editor");
  const bar = editor.getByRole("textbox", {name: "公式栏"});
  const claim = async (row: number) => {
    const target = other.locator('[data-cell="' + row + ':0"]');
    await target.dblclick();
    await other.locator(".ss-grid__editor").fill("占用" + row);
    await other.locator(".ss-grid__editor").press("Enter");
    await expect(target).toHaveText("占用" + row);
    // The editor stays in the background. Do not force a focus refresh.
    await expect(cell(row)).toHaveAttribute("data-access", "hidden", {timeout: 3500});
  };
  try {
    const result = await request.patch(url + "/spreadsheet-protections", {data: {
      sheetId: "sheet-1", column: 0, wholeRow: true, enabled: true, expectedVersion: 0, expectedRevision: 1,
    }});
    expect(result.status(), await result.text()).toBe(200);
    await Promise.all([editor.goto("./?doc=" + id), other.goto("./?doc=" + id)]);
    await cell(1).dblclick();
    const original = "=35791+SUM(B2:C2)";
    await input.fill(original);
    await claim(2);
    await expect(input).toHaveValue(original);
    // The target stays writable while the other editor claims the source
    // after the final pointer move. No mouse movement follows the claim.
    for (const mode of ["point", "move"]) {
      const row = mode === "point" ? 3 : 4;
      const start = original.indexOf("B2");
      await input.evaluate((f: HTMLInputElement, at) => f.setSelectionRange(at, at + 5), start);
      const handle = mode === "point" ? editor.locator('[data-cell="3:1"]')
        : editor.locator('.ss-grid__reference [data-ref-grip="left"]');
      await handle.hover();
      await editor.mouse.down();
      const column = mode === "point" ? 2 : 1;
      const box = (await editor.locator('[data-cell="' + row + ':' + column + '"]').boundingBox())!;
      await editor.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
      await expect(input).toHaveValue(original.replace("B2:C2", "B" + (row + 1) + ":C" + (row + 1)));
      await claim(row);
      await editor.mouse.up();
      await expect(input).toHaveValue(original);
      await expect(bar).toHaveValue(original);
      expect(await input.evaluate((f: HTMLInputElement) => [f.selectionStart, f.selectionEnd])).toEqual([start, start + 5]);
    }
    await claim(1);
    await expect(input).toHaveCount(0);
    await expect(bar).toHaveValue("");
    await expect(editor.locator(".ss-grid__reference")).toHaveCount(0);
    await expect(editor.getByRole("button", {name: "继续填写 D2"})).toHaveCount(0);
    expect(await readArtifactRevision(request, id)).toBe(5);
    expect(await (await request.get(url + "/snapshot")).text()).not.toContain("35791");
  } finally {
    await editor.close();
    await other.close();
    await request.delete(url);
  }
});
