import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision, waitForPersistedText } from "../support/fixtures.js";

test("local read-only mode blocks edits and history while find and toolbar switching remain usable", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E read-only toolbar");
  try {
    await openDocument(page, fixture.artifactId);
    const body = page.locator(".block-row__content").first();
    await body.fill("alpha beta alpha");
    await waitForPersistedText(request, fixture.artifactId, "alpha beta alpha");
    const revision = await readArtifactRevision(request, fixture.artifactId);
    await page.getByRole("tab", { name: "审阅" }).click();
    await page.getByRole("button", { name: "限制编辑", exact: true }).click();
    await page.getByRole("dialog", { name: "限制编辑" }).getByRole("button", { name: "仅本窗口只读" }).click();
    await expect(body).toHaveAttribute("contenteditable", "false");
    checkedControl("文档", "审阅 · 限制编辑", "仅本窗口只读");
    await body.click();
    await page.keyboard.type("unwanted");
    await page.keyboard.press("ControlOrMeta+z");
    await expect(body).toHaveText("alpha beta alpha");
    await page.keyboard.press("ControlOrMeta+f");
    const find = page.getByRole("searchbox", { name: "查找内容" });
    await find.pressSequentially("alpha");
    await expect(find).toBeFocused();
    await expect(page.locator(".document-find output")).toHaveText("1/2");
    await find.press("Enter");
    await expect(page.locator(".document-find output")).toHaveText("1/2");
    await find.press("Enter");
    await expect(page.locator(".document-find output")).toHaveText("2/2");
    await expect(find).toBeFocused();
    await page.getByRole("button", { name: "展开替换" }).click();
    await expect(page.getByRole("button", { name: "替换", exact: true })).toBeDisabled();
    await expect(page.getByRole("button", { name: "全部替换" })).toBeDisabled();
    await find.press("Escape");
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    const bar = page.locator(".editor__toolbar-bar");
    for (const name of ["撤销", "重做", "底纹颜色", "底纹颜色更多选项", "文字高亮", "字体颜色", "文字链接", "页面设置", "段落设置", "插入内容"]) {
      await expect(bar.getByRole("button", { name, exact: true })).toBeDisabled();
    }
    await bar.getByRole("button", { name: "菜单", exact: true }).click();
    for (const name of ["页面设置", "文字链接 (⌘K)"]) {
      await expect(page.getByRole("menuitem", { name, exact: true })).toBeDisabled();
    }
    await page.keyboard.press("Escape");
    expect(await readArtifactRevision(request, fixture.artifactId)).toBe(revision);
    await page.getByRole("button", { name: "本窗口只读 · 解除" }).click();
    await expect(body).toHaveAttribute("contenteditable", "true");
    await body.fill("editing again");
    await waitForPersistedText(request, fixture.artifactId, "editing again");
  } finally {
    await deleteFixture(request, fixture);
  }
});

test("hiding and restoring the document toolbar survives reload without a content revision", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E document toolbar modes");
  try {
    await openDocument(page, fixture.artifactId);
    const ribbon = page.getByRole("tablist", { name: "专业功能区标签" });
    const switcher = page.getByRole("button", { name: "工具栏切换" });
    await expect(ribbon).toBeVisible();
    await switcher.click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    await expect(page.getByRole("toolbar", { name: "文档工具栏" })).toBeVisible();
    await switcher.click();
    await page.getByRole("menuitem", { name: "隐藏工具栏" }).click();
    await page.reload();
    await expect(page.getByRole("toolbar", { name: "文档工具栏" })).toHaveCount(0);
    await page.getByRole("button", { name: "展开工具栏" }).click();
    await expect(ribbon).toBeVisible();
    await page.reload();
    await expect(ribbon).toBeVisible();
    expect(await readArtifactRevision(request, fixture.artifactId)).toBe(fixture.revision);
  } finally {
    await deleteFixture(request, fixture);
  }
});
