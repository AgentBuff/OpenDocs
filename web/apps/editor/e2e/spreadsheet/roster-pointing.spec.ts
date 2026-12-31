import { expect, test } from "@playwright/test";
import { sheetSession } from "../support/sheetIdentity.js";
import { readArtifactRevision } from "../support/fixtures.js";

test("管理员撤回正在点选公式的行，鼠标松开后清空草稿和引用框，不回写也不在重新授权后恢复", async ({ request, browser }) => {
  const root = "http://127.0.0.1:8788/api/artifacts";
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "拖选期间收回权限" } });
  const { id } = await created.json();
  const url = root + "/" + id;
  const editor = await browser.newPage(sheetSession("writer"));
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
    await editor.goto("/?doc=" + id);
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
