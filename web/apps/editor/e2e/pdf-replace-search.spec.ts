import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import {
  pdfButton,
  pdfFixture,
  pdfRoot,
  uploadPdf,
} from "./support/pdfFixture.js";

test("PDF 替换可选择保留各页可见横排文字，不带回被遮挡、不可见或已替换文字", async ({
  page,
  request,
}, info) => {
  const source = pdfFixture([
    "BT /F1 16 Tf 60 275 Td (Covered) Tj ET\n1 1 1 rg 0 240 410 80 re f\n" +
      "BT /F1 16 Tf 3 Tr 60 160 Td (Invisible) Tj ET\n",
  ]);
  const original = pdfRoot + "/" + (await uploadPdf(page, source));
  let saved: string | undefined;
  try {
    await expect(page.locator(".pdf-text")).toContainText("Covered");
    await expect(page.locator(".pdf-text")).toContainText("Invisible");
    await pdfButton(page, "替换原文").click();
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    const keep = panel.getByRole("checkbox", {
      name: "保留其他横排文字的搜索和复制",
    });
    await expect(keep).not.toBeChecked();
    await keep.check();
    await expect(panel.getByLabel("替换为")).toHaveValue("Procurement");
    await panel.getByLabel("替换为").fill("采购 2026");
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByText("下载替换副本").click(),
    ]);
    const bytes = await readFile(await download.path());
    await info.attach("searchable.pdf", {
      body: bytes,
      contentType: "application/pdf",
    });
    expect(await (await request.get(original + "/source")).body()).toEqual(
      source,
    );
    saved = pdfRoot + "/" + (await uploadPdf(page, bytes));
    const layer = page.locator(".pdf-text");
    await expect(layer).toContainText(/采购\s*2026/);
    await expect(layer).toContainText("AgentBuff Office");
    await expect(layer).not.toContainText(/Procurement|Invisible|Covered/);
    for (const title of ["Delivery", "Settlement"]) {
      await pdfButton(page, "下一页").click();
      await expect(layer).toContainText(title);
      await expect(layer).toContainText("AgentBuff Office");
      await expect(layer).not.toContainText("采购");
    }
  } finally {
    if (saved) await request.delete(saved);
    await request.delete(original);
  }
});

test("同页三处相同文字按选区仅替换中间一处，其他两处可检索，半遮挡内容不进文字层", async ({
  page,
  request,
}, info) => {
  const sample = pdfFixture(
    [
      "BT /F1 24 Tf 62 315 Td (Procurement) Tj ET\n" +
        "BT /F1 24 Tf 62 240 Td (Procurement) Tj ET\n" +
        "BT /F1 20 Tf 62 150 Td (PartialSecret) Tj ET\n1 1 1 rg 118 140 160 45 re f\n",
    ],
    ["Procurement"],
  );
  const first = pdfRoot + "/" + (await uploadPdf(page, sample));
  let copy = "";
  try {
    const items = page
      .locator(".pdf-text")
      .getByText("Procurement", { exact: true });
    await expect(items).toHaveCount(3);
    await items.nth(1).dblclick();
    await expect(pdfButton(page, "高亮")).toBeEnabled();
    await pdfButton(page, "替换原文").click();
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    await expect(panel.locator("option:checked")).toContainText("第 2 / 3 处");
    await panel.getByLabel("替换为").fill("中间一处");
    await panel.getByLabel("保留其他横排文字的搜索和复制").check();
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByText("下载替换副本").click(),
    ]);
    const result = await readFile(await download.path());
    await info.attach("repeat.pdf", {
      body: result,
      contentType: "application/pdf",
    });
    copy = pdfRoot + "/" + (await uploadPdf(page, result));
    await expect(items).toHaveCount(2);
    const middle = page
      .locator(".pdf-text")
      .getByText("中间一处", { exact: true });
    const y = (await middle.boundingBox())!.y;
    expect((await items.first().boundingBox())!.y).toBeLessThan(y);
    expect((await items.last().boundingBox())!.y).toBeGreaterThan(y);
    await expect(page.locator(".pdf-text")).not.toContainText("PartialSecret");
  } finally {
    if (copy) await request.delete(copy);
    await request.delete(first);
  }
});
