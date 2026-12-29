import { expect, test, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { pdfFixture } from "./support/pdfFixture.js";
import { checkedControl } from "./support/toolbarChecks.js";

async function upload(page: Page, buffer: Buffer) {
  await page.goto("/");
  const file = page.waitForEvent("filechooser");
  await page.locator(".head-actions").getByText("导入文件").click();
  const uploaded = page.waitForResponse(
    (r) =>
      r.url().includes("/api/artifacts/import") &&
      r.request().method() === "POST",
  );
  await (
    await file
  ).setFiles({ name: "标注.pdf", mimeType: "application/pdf", buffer });
  const response = await uploaded;
  expect(response.ok(), await response.text()).toBeTruthy();
  await expect(page.locator(".pdf-paper[data-ready=true]")).toBeVisible();
  return "/api/artifacts/" + (await response.json()).id;
}

test("替换 PDF 原文仅输出独立副本，中文字符可以选取且原件未改", async ({
  page,
  request,
}) => {
  const source = pdfFixture();
  const url = await upload(page, source);
  let copy: string | undefined;
  try {
    await page.getByRole("button", { name: "替换原文" }).click();
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    const input = panel.getByLabel("替换为");
    await expect(input).toHaveValue("Procurement");
    await input.fill("采购 2026");
    const [saved] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByText("下载替换副本").click(),
    ]);
    const bytes = await readFile(await saved.path());
    expect(bytes.toString("latin1")).toContain("/Subtype /Type3");
    expect(bytes.toString("latin1")).not.toContain("Procurement");
    await test
      .info()
      .attach("changed.pdf", { body: bytes, contentType: "application/pdf" });
    expect(await (await request.get(url + "/source")).body()).toEqual(source);
    copy = await upload(page, bytes);
    await expect(page.locator(".pdf-text")).toContainText(/采购\s*2026/);
    await expect(page.locator(".pdf-text")).not.toContainText("Procurement");
    await expect(
      page.getByRole("toolbar", { name: "PDF 工具栏" }),
    ).toContainText("/ 3");
    checkedControl("PDF", "阅读与文件", "替换原文");
  } finally {
    if (copy) await request.delete(copy);
    await request.delete(url);
  }
});

test("替换时同文按位置列出，下载前撤销编辑权限会停止导出", async ({
  page,
  request,
}) => {
  const url = await upload(
    page,
    pdfFixture(
      ["BT /F1 24 Tf 55 260 Td (Procurement) Tj ET\n"],
      ["Procurement"],
    ),
  );
  try {
    let checks = 0;
    let downloads = 0;
    page.on("download", () => {
      downloads++;
    });
    await page.route("**" + url + "/access", async (route) => {
      const response = await route.fetch();
      const access = await response.json();
      if (++checks >= 3) access.role = "viewer";
      await route.fulfill({ response, json: access });
    });
    await page.getByRole("button", { name: "替换原文" }).click();
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    await expect(panel.getByLabel("替换为")).toHaveValue("Procurement");
    await expect(panel.locator("option")).toHaveCount(3);
    await expect(panel.locator("option").nth(1)).toHaveText("AgentBuff Office");
    await expect(panel.locator("option").last()).toContainText("第 2 / 2 处");
    await panel.getByLabel("替换为").fill("新文字");
    await panel.getByText("下载替换副本").click();
    await expect(panel).toContainText("没有编辑权限");
    expect(downloads).toBe(0);
  } finally {
    await request.delete(url);
  }
});
