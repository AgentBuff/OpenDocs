import { actorHeaders, hasTestIdentities } from "./support/officeIdentity.js";
import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import {
  pdfButton,
  pdfRoot,
  uploadPdf,
  pdfFixture,
} from "./support/pdfFixture.js";

test("另存 PDF 到个人文件保留原件与权限隔离，重开可继续替换中文", async ({
  page,
  request,
}, info) => {
  const source = pdfFixture([], ["Procurement"]);
  const original = pdfRoot + "/" + (await uploadPdf(page, source));
  let copy = "";
  try {
    const peer = { headers: actorHeaders("pdf-copy-reader") };
    const snapshot = await (await request.get(original + "/snapshot")).json();
    if (hasTestIdentities) {
      expect(
        (
          await request.put(original + "/collaborators/pdf-copy-reader", {
            data: { role: "editor" },
          })
        ).ok(),
      ).toBe(true);
      expect((await request.get(original + "/source", peer)).ok()).toBe(true);
    }
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    await pdfButton(page, "替换原文").click();
    await panel.getByLabel("替换为").fill("季度采购");
    await panel.getByLabel("保留其他横排文字的搜索和复制").check();
    const [response] = await Promise.all([
      page.waitForResponse(
        (r) =>
          r.url().endsWith("/api/artifacts/import") &&
          r.request().method() === "POST",
      ),
      panel.getByText("保存到个人文件", { exact: true }).click(),
    ]);
    expect(response.status(), await response.text()).toBe(201);
    const { id } = await response.json();
    copy = pdfRoot + "/" + id;
    expect(copy).not.toBe(original);
    await expect(panel).toContainText("副本已保存到个人文件");
    if (hasTestIdentities) {
      for (const path of ["/snapshot", "/source", "/access"])
        expect([403, 404]).toContain(
          (await request.get(copy + path, peer)).status(),
        );
    }
    const saved = await (await request.get(copy + "/source")).body();
    await info.attach("saved.pdf", {
      body: saved,
      contentType: "application/pdf",
    });
    await panel.getByRole("link", { name: "打开副本" }).click();
    await expect(page.locator(".pdf-text")).toContainText("季度采购");
    await page.reload();
    await expect(page.locator(".pdf-text")).toContainText("AgentBuff Office");
    await pdfButton(page, "替换原文").click();
    await expect(panel.getByLabel("替换为")).toHaveValue("季度采购");
    await panel.getByLabel("替换为").fill("Budget");
    const [download] = await Promise.all([
      page.waitForEvent("download"),
      panel.getByText("下载替换副本").click(),
    ]);
    await info.attach("edited.pdf", {
      body: await readFile(await download.path()),
      contentType: "application/pdf",
    });
    expect(await (await request.get(copy + "/source")).body()).toEqual(saved);
    expect(await (await request.get(original + "/source")).body()).toEqual(
      source,
    );
    expect(
      (await (await request.get(original + "/snapshot")).json()).artifact,
    ).toEqual(snapshot.artifact);
  } finally {
    if (copy) await request.delete(copy);
    await request.delete(original);
  }
});

test("保存 PDF 前启用安全水印会阻止创建副本", async ({ page, request }) => {
  const url = pdfRoot + "/" + (await uploadPdf(page));
  try {
    const panel = page.getByRole("dialog", { name: "替换 PDF 原文" });
    const writes: string[] = [];
    page.on("request", (r) => {
      if (r.method() === "POST" && r.url().endsWith("/api/artifacts/import"))
        writes.push(r.url());
    });
    await pdfButton(page, "替换原文").click();
    await panel.getByLabel("替换为").fill("季度采购");
    await page.route("**/access", async (route) => {
      const response = await route.fetch();
      await route.fulfill({
        response,
        json: {
          ...(await response.json()),
          watermark: "内部",
          enforcedWatermark: true,
        },
      });
    });
    await panel.getByText("保存到个人文件", { exact: true }).click();
    await expect(panel).toContainText("文件启用了安全水印");
    expect(writes).toEqual([]);
  } finally {
    await request.delete(url);
  }
});
