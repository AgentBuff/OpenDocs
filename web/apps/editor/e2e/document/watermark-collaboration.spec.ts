import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { expect, test, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

async function showWatermark(page: Page) {
  await page.getByRole("tab", { name: "页面", exact: true }).click();
  await page.getByRole("button", { name: "水印", exact: true }).click();
  return page.getByRole("dialog", { name: "文档水印" });
}

test("协作者修改水印时保留本地草稿，阻止过期应用和清除，重开显示最新水印", async ({ page, browser, request }, info) => {
  const file = await createDocumentFixture(request, "双端水印核对");
  const id = file.artifactId;
  const writer = await fixtureMember("writer-" + crypto.randomUUID());
  const other = await browser.newPage(actorSession(actorHeaders(writer)));
  try {
    const base = "http://127.0.0.1:8788/api/artifacts/" + id;
    expect((await request.put(base + "/collaborators/" + writer, { data: { role: "editor" } })).ok()).toBe(true);
    await openDocument(page, id);
    const initial = await showWatermark(page);
    await initial.getByRole("textbox").fill("第一版");
    await initial.getByText("应用水印").click();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(file.revision + 1);
    await openDocument(other, id);
    const local = await showWatermark(page);
    await local.getByRole("textbox").fill("尚未提交的意见稿");
    const remote = await showWatermark(other);
    await expect(remote.getByRole("textbox")).toHaveValue("第一版");
    checkedControl("文档", "页面 · 水印", "应用水印");
    await remote.getByRole("textbox").fill("协作版");
    await remote.getByText("应用水印").click();
    await expect(local.getByRole("alert")).toContainText("文档水印已更新");
    await expect(local.getByRole("textbox")).toHaveValue("尚未提交的意见稿");
    for (const name of ["应用水印", "清除水印"]) {
      const action = local.getByRole("button", { name });
      await expect(action).toBeDisabled();
      await action.evaluate(el => (el as HTMLButtonElement).click());
      await expect(local).toBeVisible();
    }
    await info.attach("watermark-conflict.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
    await local.getByRole("button", { name: "关闭", exact: true }).click();
    const updated = await showWatermark(page);
    await expect(updated.getByRole("textbox")).toHaveValue("协作版");
    await expect(updated.getByText("应用水印")).toBeEnabled();
    await expect(updated.getByText("清除水印")).toBeEnabled();
    expect(await readArtifactRevision(request, id)).toBe(file.revision + 2);
    await updated.getByRole("button", { name: "清除水印" }).click();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(file.revision + 3);
    await expect(other.locator(".block-editor__watermark")).toHaveCount(0);
    await expect((await showWatermark(other)).getByRole("checkbox")).not.toBeChecked();
    checkedControl("文档", "页面 · 水印", "清除水印");
    for (const name of ["应用水印", "清除水印"]) checkedGuard("文档", "页面 · 水印", name);
  } finally {
    await other.close();
    await deleteFixture(request, file);
  }
});
