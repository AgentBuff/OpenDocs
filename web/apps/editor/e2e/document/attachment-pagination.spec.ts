import { expect, test, type APIRequestContext, type Locator } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, type DocumentFixture } from "../support/fixtures.js";

const artifacts = "http://127.0.0.1:8788/api/artifacts";

async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${artifacts}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const { artifact } = await response.json() as SnapshotEnvelope;
  if (artifact.payload.kind !== "document") throw new Error("expected document fixture");
  return { revision: artifact.revision, model: artifact.payload.data };
}

async function configuredPreviewFixture(request: APIRequestContext, id: string) {
  const { model, revision } = await snapshot(request, id);
  const first = model.blocks[0];
  const final = {
    ...first,
    id: "forced-break",
    content: { text: "强制分页后的短段落", runs: [] },
    presentation: { ...first.presentation, pageBreakBefore: true },
  };
  const commands: DocumentCommand[] = [
    {
      type: "replaceBlockText",
      blockId: first.id,
      content: { text: "第一页开头 " + "这个段落应根据浏览器排版连续换行。".repeat(100) + " 长段落结尾", runs: [] },
    },
    { type: "insertBlock", block: final, index: 1 },
    {
      type: "upsertSection", index: 0, section: {
        id: "print-section", startBlockId: first.id,
        pageSetup: { width: 330, height: 300, marginTop: 30, marginBottom: 30, marginLeft: 28, marginRight: 28 },
        header: {
          default: { segments: [{ type: "text", content: { text: "普通页眉", runs: [] } }] },
          firstPage: { segments: [{ type: "text", content: { text: "首页专用页眉", runs: [] } }] },
          evenPages: { segments: [{ type: "text", content: { text: "偶数页眉", runs: [] } }] },
        },
        footer: { default: { segments: [{ type: "pageNumber" }] }, firstPage: null, evenPages: null },
        pageNumbering: { startAt: 1, format: "upperRoman" },
      },
    },
  ];
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${artifacts}/${id}/transactions`, {
    headers: { "If-Match": `"${revision}"`, "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1, transactionId, intentId: transactionId, artifactId: id, actorId: "e2e-preview",
      baseRevision: revision, origin: "local",
      commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })),
    },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
}

// Reading textContent cannot distinguish the visible lines from the clipped portion
// of a long paragraph. Measure the selected text against the current page viewport.
function markerOffset(slice: Locator, marker: string) {
  return slice.evaluate((element, text) => {
    const viewport = element.getBoundingClientRect();
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const index = node.textContent?.indexOf(text) ?? -1;
      if (index < 0) continue;
      const range = document.createRange();
      range.setStart(node, index);
      range.setEnd(node, index + text.length);
      const rect = range.getBoundingClientRect();
      if (rect.height > 0 && rect.top >= viewport.top - 1 && rect.bottom <= viewport.bottom + 1) {
        return rect.top - viewport.top;
      }
    }
    return null;
  }, marker);
}

test.describe("online Docs attachments and pagination", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request); });
  test.afterEach(async ({ request }) => { if (fixture) await deleteFixture(request, fixture); });

  test("uploads a standalone file from the editor, reopens and downloads its bytes, then undoes and redoes the insertion", async ({ page, request }) => {
    const name = "附件原件.dat";
    const bytes = Buffer.from([0, 3, 13, 10, 127, 128, 254, 255]);
    await openDocument(page, fixture.artifactId);
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    await page.getByRole("button", { name: "插入内容" }).click();
    const chooser = page.waitForEvent("filechooser");
    await page.getByRole("menuitem", { name: "附件", exact: true }).click();
    await (await chooser).setFiles({ name, mimeType: "application/octet-stream", buffer: bytes });
    const file = page.getByRole("link", { name: `下载 ${name}` });
    const attachments = async () => (await snapshot(request, fixture.artifactId)).model.blocks.filter(block => block.kind.type === "attachment");
    await expect(file).toBeVisible();
    await expect.poll(async () => (await attachments()).length).toBe(1);
    const [persisted] = await attachments();
    expect(persisted).toMatchObject({ content: null, data: { type: "attachment", data: { fileName: name, size: bytes.length } } });

    await page.reload();
    await expect(file).toBeVisible();
    const downloading = page.waitForEvent("download");
    await file.click();
    const download = await downloading;
    expect(download.suggestedFilename()).toBe(name);
    const stream = await download.createReadStream();
    if (!stream) throw new Error("browser download did not provide a file");
    const chunks: Buffer[] = [];
    for await (const chunk of stream) chunks.push(Buffer.from(chunk));
    expect(Buffer.concat(chunks)).toEqual(bytes);

    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(async () => (await attachments()).length).toBe(0);
    await expect(file).toHaveCount(0);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.keyboard.press("ControlOrMeta+Shift+z");
    await expect.poll(attachments).toEqual([persisted]);
    await expect(file).toBeVisible();
  });

  test("paginates a single long paragraph by layout, honors a forced break and leaves the document untouched", async ({ page, request }, info) => {
    await configuredPreviewFixture(request, fixture.artifactId);
    const original = await snapshot(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    const status = preview.getByRole("status");
    const paper = preview.locator(".document-preview__paper");
    const slice = paper.locator(".document-preview__slice");
    await expect(status).toHaveText(/第\s*1\s*\/\s*\d+\s*页/);
    const count = Number((await status.innerText()).match(/\/\s*(\d+)/)?.[1]);
    expect(count).toBeGreaterThanOrEqual(3);
    await expect(paper).toContainText("首页专用页眉");
    await expect(paper.getByText("I", { exact: true })).toBeVisible();
    await expect(preview.getByRole("button", { name: "上一页" })).toBeDisabled();
    expect(await markerOffset(slice, "第一页开头")).not.toBeNull();
    await paper.screenshot({ path: info.outputPath("first-page.png") });
    expect(await markerOffset(slice, "强制分页后的短段落")).toBeNull();

    const next = preview.getByRole("button", { name: "下一页" });
    for (let current = 2; current <= count; current++) {
      await next.click();
      await expect(status).toHaveText(new RegExp(`第\\s*${current}\\s*/\\s*${count}\\s*页`));
      if (current === 2) {
        await expect(paper).toContainText("偶数页眉");
        await expect(paper.getByText("II", { exact: true })).toBeVisible();
      }
      if (current < count) expect(await markerOffset(slice, "强制分页后的短段落")).toBeNull();
      if (current === count - 1) expect(await markerOffset(slice, "长段落结尾")).not.toBeNull();
    }
    await expect(next).toBeDisabled();
    const offset = await markerOffset(slice, "强制分页后的短段落");
    expect(offset).not.toBeNull();
    expect(offset!).toBeLessThan(50);
    await paper.screenshot({ path: info.outputPath("forced-page.png") });
    expect(await markerOffset(slice, "长段落结尾")).toBeNull();
    await preview.getByRole("button", { name: "上一页" }).click();
    expect(await markerOffset(slice, "长段落结尾")).not.toBeNull();
    // Capture the physical sheets handed to the native print dialog without opening OS UI in CI.
    await page.evaluate(() => {
      window.print = () => {
        const output = document.querySelector(".document-preview-print");
        const sheets = [...(output?.querySelectorAll<HTMLElement>(".document-preview__paper") ?? [])];
        document.documentElement.dataset.printedPreview = JSON.stringify({
          count: sheets.length,
          firstHeader: sheets[0]?.querySelector(".document-preview__band")?.textContent,
          lastBody: sheets.at(-1)?.querySelector(".document-preview__slice")?.textContent,
          paper: sheets[0]?.style.page,
        });
      };
    });
    await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect.poll(() => page.locator("html").getAttribute("data-printed-preview")).toBeTruthy();
    const printed = JSON.parse((await page.locator("html").getAttribute("data-printed-preview"))!);
    expect(printed).toMatchObject({ count, firstHeader: "首页专用页眉" });
    expect(printed.paper).toBeTruthy();
    expect(printed.lastBody).toContain("强制分页后的短段落");
    await preview.getByRole("button", { name: "关闭" }).click();
    await expect(preview).toHaveCount(0);
    expect(await snapshot(request, fixture.artifactId)).toEqual(original);
  });
});
