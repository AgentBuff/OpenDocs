import { actorHeaders, actorSession } from "./support/officeIdentity.js";
import { expect, test, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { pdfFixture } from "./support/pdfFixture.js";

async function upload(page: Page, buffer: Buffer) {
  await page.goto("/");
  const file = page.waitForEvent("filechooser");
  await page.locator(".head-actions").getByText("导入文件").click();
  const uploaded = page.waitForResponse(r => r.url().includes("/api/artifacts/import") && r.request().method() === "POST");
  await (await file).setFiles({ name: "标注.pdf", mimeType: "application/pdf", buffer });
  const response = await uploaded;
  expect(response.ok(), await response.text()).toBeTruthy();
  await expect(page.locator(".pdf-paper[data-ready=true]")).toBeVisible();
  return "/api/artifacts/" + (await response.json()).id;
}

async function scanned(page: Page) {
  const encoded = await page.evaluate(() => {
    const canvas = document.createElement("canvas");
    canvas.width = 1050; canvas.height = 210;
    const ctx = canvas.getContext("2d")!;
    ctx.fillStyle = "white"; ctx.fillRect(0, 0, 1050, 210);
    ctx.font = "80px Arial"; ctx.fillStyle = "black";
    ctx.fillText("LOCAL DOCS 2026", 72, 132);
    return canvas.toDataURL("image/jpeg", 0.97).split(",")[1]!;
  });
  const jpeg = Buffer.from(encoded, "base64");
  const ops = "q 525 0 0 105 0 0 cm /Img Do Q";
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 525 105] /Resources << /XObject << /Img 5 0 R >> >> /Contents 4 0 R >>",
    "<< /Length " + ops.length + " >>\nstream\n" + ops + "\nendstream",
    "<< /Type /XObject /Subtype /Image /Width 1050 /Height 210 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length " +
      jpeg.length + " >>\nstream\n" + jpeg.toString("latin1") + "\nendstream",
  ];
  let pdf = "%PDF-1.4\n";
  let xref = "xref\n0 6\n0000000000 65535 f \n";
  objects.forEach((content, i) => {
    xref += String(pdf.length).padStart(10, "0") + " 00000 n \n";
    pdf += (i + 1) + " 0 obj\n" + content + "\nendobj\n";
  });
  return Buffer.from(pdf + xref + "trailer\n<< /Root 1 0 R /Size 6 >>\nstartxref\n" + pdf.length + "\n%%EOF\n", "latin1");
}

test("扫描 PDF 本机定位文字，标注和图片导出落在同一词，原件不变", async ({ page, request }) => {
  test.setTimeout(120000);
  const original = await scanned(page);
  const url = await upload(page, original);
  const button = (name: string) => page.getByRole("button", { name, exact: true });
  try {
    await button("识别第 1 页文字").click();
    await button("取消识别").click();
    await button("识别第 1 页文字").click();
    const word = page.locator(".pdf-text [data-ocr]").filter({ hasText: "DOCS" }).first();
    await expect(word).toBeVisible({ timeout: 75000 });
    await word.dblclick();
    await button("高亮").click();
    await expect(page.locator(".pdf-mark.highlight")).toHaveCount(1);
    const { threads } = await (await request.get(url + "/reviews")).json();
    expect(threads).toHaveLength(1);
    const mark = threads[0].anchor.pdf;
    expect(mark.quote).toBe("DOCS");
    const [x, y, w, h] = mark.rects[0];
    expect(x).toBeGreaterThan(0.25);
    expect(x + w).toBeLessThan(0.65);
    expect(y).toBeGreaterThan(0.2);
    expect(y + h).toBeLessThan(0.8);
    await page.reload();
    await expect(page.locator(".pdf-mark.highlight")).toHaveCount(1);
    await expect(page.locator("[data-ocr]")).toHaveCount(0);
    await button("PDF 转图片").click();
    const download = page.waitForEvent("download");
    await button("导出图片").click();
    const png = await readFile(await (await download).path());
    const highlighted = await page.evaluate(async ({ bytes, x, y, w, h }) => {
      const img = await createImageBitmap(new Blob([Uint8Array.from(bytes)], { type: "image/png" }));
      const canvas = document.createElement("canvas");
      canvas.width = img.width; canvas.height = img.height;
      const ctx = canvas.getContext("2d")!;
      ctx.drawImage(img, 0, 0);
      const pixels = ctx.getImageData(img.width * x, img.height * y, img.width * w, img.height * h).data;
      img.close();
      return pixels.some((n, i) => i % 4 === 0 && n > pixels[i + 2]! + 25);
    }, { bytes: Array.from(png), x, y, w, h });
    expect(highlighted).toBeTruthy();
    expect((await (await request.get(url + "/source")).body()).equals(original)).toBeTruthy();
  } finally { await request.delete(url); }
});

test("跨越原八页上限反选，逐页提交且不串页", async ({ page, request }) => {
  const names = Array.from({ length: 10 }, (_, index) => "Chapter" + index);
  const url = await upload(page, pdfFixture([], names));
  try {
    await page.getByRole("button", { name: "跨页选取" }).click();
    await page.getByLabel("连续选取页数").selectOption("10");
    await expect(page.locator(".pdf-paper[data-ready=true] .pdf-text")).toHaveCount(10);
    await page.locator(".pdf-text").evaluateAll(nodes => {
      const start = nodes[0]!.querySelector("span")!.firstChild!;
      const end = nodes[9]!.querySelector("span")!.firstChild!;
      window.getSelection()!.setBaseAndExtent(end, 8, start, 0);
      nodes[0]!.dispatchEvent(new PointerEvent("pointerup", { bubbles: true }));
    });
    await page.getByRole("button", { name: "高亮", exact: true }).click();
    await expect(page.locator(".pdf-paper:has(.pdf-mark.highlight)")).toHaveCount(10);
    const { threads } = await (await request.get(url + "/reviews")).json();
    expect(threads).toHaveLength(10);
    for (const t of threads) expect(t.anchor.pdf.quote).toContain(names[t.anchor.pdf.page - 1]);
  } finally { await request.delete(url); }
});

test("禁复制的扫描预览不提供识别入口，不请求原件和 OCR 资源", async ({ page, browser, request }) => {
  test.setTimeout(90000);
  const url = await upload(page, await scanned(page));
  const id = url.split("/").at(-1)!;
  const user = "scan-viewer";
  const viewer = await browser.newPage(actorSession(actorHeaders(user)));
  try {
    expect((await request.put(url + "/collaborators/" + user, { data: { role: "viewer" } })).ok()).toBeTruthy();
    const current = await (await request.get(url + "/security")).json();
    expect((await request.put(url + "/security", { data: { ...current, allowCopy: false } })).ok()).toBeTruthy();
    const paths: string[] = [];
    viewer.on("request", r => paths.push(new URL(r.url()).pathname));
    await viewer.goto("/?doc=" + id + "&shared=1");
    await expect(viewer.locator(".pdf-paper[data-ready=true] canvas")).toBeVisible();
    await expect(viewer.getByRole("button", { name: /识别第/ })).toHaveCount(0);
    await expect(viewer.locator(".pdf-text")).toHaveCount(0);
    expect(paths).toContain(url + "/projection/pdf/1");
    expect(paths.some(path => path.endsWith("/source") || path.includes("/ocr/v7/"))).toBe(false);
  } finally {
    await viewer.close();
    await request.delete(url);
  }
});
