import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test } from "@playwright/test";
import { deleteFixture, readArtifactRevision } from "../support/fixtures.js";

test("toolbar modes preserve sheet edits, category access and a way back after reload", async ({ page, request }) => {
  const response = await request.post("http://127.0.0.1:8788/api/artifacts", {
    data: { kind: "spreadsheet", title: "E2E toolbar modes" },
  });
  expect(response.ok()).toBeTruthy();
  const { id } = await response.json() as { id: string };
  const selectMode = async (name: string) => {
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name, exact: true }).click();
  };
  try {
    await page.setViewportSize({ width: 900, height: 720 });
    await page.goto(`/?doc=${id}`);
    const first = page.locator("[data-cell='0:0']");
    await first.click();
    const revision = await readArtifactRevision(request, id);
    const tabs = page.getByRole("tablist", { name: "功能区标签页" });
    const category = page.getByRole("button", { name: "功能区分类" });
    const home = page.getByRole("toolbar", { name: "开始", exact: true });
    const bold = home.getByRole("button", { name: "加粗", exact: true });
    await expect(tabs).toBeVisible();
    await selectMode("简约工具栏");
    await expect(tabs).toBeHidden();
    checkedControl("表格", "公式栏", "工具栏切换");
    await expect(home).toBeVisible();
    expect(await home.evaluate(el => el.clientHeight)).toBeLessThan(50);
    await bold.click();
    await expect(bold).toHaveAttribute("aria-pressed", "true");
    await expect.poll(() => readArtifactRevision(request, id)).toBe(revision + 1);
    await category.click();
    await page.getByRole("option", { name: "数据", exact: true }).click();
    await expect(page.getByRole("toolbar", { name: "数据", exact: true })).toBeVisible();
    await selectMode("经典工具栏");
    await expect(tabs.getByRole("tab", { name: "数据" })).toHaveAttribute("aria-selected", "true");
    await selectMode("隐藏工具栏");
    await page.reload();
    await expect(page.getByRole("button", { name: "展开工具栏" })).toBeVisible();
    await expect(page.getByRole("region", { name: "电子表格功能区" })).toHaveCount(0);
    await first.click();
    const actions = page.getByRole("group", { name: "表格快捷操作" });
    await actions.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(revision + 2);
    await actions.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(revision + 3);
    await page.getByRole("button", { name: "展开工具栏" }).click();
    await expect(bold).toHaveAttribute("aria-pressed", "true");
    expect(await readArtifactRevision(request, id)).toBe(revision + 3);
    await selectMode("简约工具栏");
    await page.reload();
    await first.click();
    await expect(category).toBeVisible();
    await home.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(bold).toHaveAttribute("aria-pressed", "false");
    await expect.poll(() => readArtifactRevision(request, id)).toBe(revision + 4);
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});
