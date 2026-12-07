import { expect, test, type APIRequestContext } from "@playwright/test";
import { defaultImageTransform, type DocumentCommand, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const result = await response.json() as SnapshotEnvelope;
  if (result.artifact.payload.kind !== "document") throw new Error("not document");
  return { revision: result.artifact.revision, model: result.artifact.payload.data };
}

async function seedOnlyImage(request: APIRequestContext, id: string, withChildNote: boolean) {
  const initial = await snapshot(request, id);
  const first = initial.model.blocks[0];
  const response = await request.post(`${endpoint}/${id}/assets`, { multipart: { file: {
    name: "singleton.svg", mimeType: "image/svg+xml",
    buffer: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><rect width="120" height="60" fill="blue"/></svg>'),
  } } });
  expect(response.ok(), await response.text()).toBeTruthy();
  const asset = await response.json() as { assetId: string };
  const band = (text: string) => ({ default: { segments: [{ type: "text" as const, content: { text, runs: [] } }] }, firstPage: null, evenPages: null });
  const commands: DocumentCommand[] = [
    { type: "insertBlock", index: 0, block: { ...first, id: "only-image", kind: { type: "image" }, content: null, children: [], data: { type: "image", data: {
      assetId: asset.assetId, alt: "Singleton image", originalAssetId: null, transform: defaultImageTransform(), size: { width: 120, height: 60, lockAspectRatio: true }, placement: { offsetX: 0, offsetY: 0 }, caption: "",
    } } } },
    { type: "deleteBlock", blockId: first.id },
    { type: "upsertSection", index: 0, section: { id: "only-section", startBlockId: "only-image", pageSetup: null, header: band("Keep header"), footer: band("Keep footer"), pageNumbering: null } },
  ];
  if (withChildNote) commands.push(
    { type: "insertBlock", parentId: "only-image", index: 0, block: { ...first, id: "image-child", content: { text: "Child annotation", runs: [] } } },
    { type: "upsertNote", noteKind: "footnote", note: { id: "child-note", anchor: { blockId: "image-child", rowId: null, cellId: null, start: 0, end: 5 }, content: [{ text: "Note restored by undo", runs: [] }] } },
  );
  const transactionId = crypto.randomUUID();
  const commit = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${initial.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: initial.revision, transactionId, intentId: crypto.randomUUID(), actorId: "singleton-fixture", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(commit.ok(), await commit.text()).toBeTruthy();
  return (await snapshot(request, id)).model;
}

for (const mode of ["button", "Delete", "Backspace"] as const) {
  test(`${mode} deletes the only image${mode === "Delete" ? " and its annotated subtree" : ""} into an editable paragraph with atomic history`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, "E2E singleton image deletion");
    try {
      const before = await seedOnlyImage(request, fixture.artifactId, mode === "Delete");
      await page.goto(`/?doc=${fixture.artifactId}`);
      const image = page.getByRole("group", { name: "Singleton image", exact: true });
      await expect(image).toBeVisible();
      await image.click();
      if (mode === "button") await page.getByRole("button", { name: "删除图片", exact: true }).click();
      else await page.keyboard.press(mode);
      await expect(image).toHaveCount(0);
      const text = page.locator(".block-row__content");
      await expect(text).toHaveCount(1); await expect(text).toHaveText("");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const after = (await snapshot(request, fixture.artifactId)).model;
      expect(after.root).toHaveLength(1); expect(after.blocks).toHaveLength(1);
      expect(after.blocks[0].kind).toEqual({ type: "paragraph" });
      expect(after.blocks[0].content).toEqual({ text: "", runs: [] });
      expect(after.pageSetup).toEqual(before.pageSetup);
      expect(after.pageSemantics.sections).toEqual([{ ...before.pageSemantics.sections[0], startBlockId: after.root[0] }]);
      expect(after.pageSemantics.footnotes).toEqual([]);
      if (mode === "Delete") {
        await text.click();
        await page.keyboard.press("ControlOrMeta+z");
      } else await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(async () => (await snapshot(request, fixture.artifactId)).model).toEqual(before);
      await expect(image).toBeVisible();
      if (mode === "Delete") {
        // The entire virtual root was replaced by history. The newly mounted
        // object must own the next shortcut without a second click.
        expect(await image.evaluate(element => document.activeElement === element)).toBe(true);
      }
      await expect.poll(() => image.locator("img").evaluate(element => (element as HTMLImageElement).naturalWidth)).toBe(120);
      if (mode === "Delete") await page.keyboard.press("ControlOrMeta+Shift+z");
      else await page.getByRole("button", { name: "重做", exact: true }).click();
      await expect.poll(async () => (await snapshot(request, fixture.artifactId)).model).toEqual(after);
      if (mode === "Delete") {
        await expect(text).toBeVisible();
        expect(await text.evaluate(element => document.activeElement === element)).toBe(true);
      }
      await page.reload();
      await expect(image).toHaveCount(0); await expect(text).toHaveCount(1); await expect(text).toHaveText("");
      await text.click(); await page.keyboard.type("Continue editing");
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      expect((await snapshot(request, fixture.artifactId)).model.blocks[0].content?.text).toBe("Continue editing");
    } finally { await deleteFixture(request, fixture); }
  });
}

test("image metadata inputs keep Delete, Backspace and Enter as text editing keys", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E image metadata keyboard isolation");
  try {
    const before = await seedOnlyImage(request, fixture.artifactId, false);
    await page.goto(`/?doc=${fixture.artifactId}`);
    const image = page.locator(".block-image");
    await image.click();
    await page.getByRole("button", { name: "图片替代文本", exact: true }).click();
    const alt = page.getByRole("dialog", { name: "图片替代文本", exact: true }).getByRole("textbox");
    await alt.press("ControlOrMeta+a"); await alt.press("Backspace"); await alt.press("Enter");
    await expect(image).toHaveCount(1);
    await expect(image.locator("img")).toHaveAttribute("alt", "");
    await page.getByRole("button", { name: "图片题注", exact: true }).click();
    const caption = page.getByRole("dialog", { name: "图片题注", exact: true }).getByRole("textbox");
    await caption.fill("Replace this caption"); await caption.press("ControlOrMeta+a"); await caption.press("Delete");
    await caption.fill("Kept caption"); await caption.press("Enter");
    await expect(image).toHaveCount(1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const after = (await snapshot(request, fixture.artifactId)).model;
    expect(after.root).toEqual(before.root); expect(after.blocks).toHaveLength(1);
    expect(after.pageSemantics).toEqual(before.pageSemantics);
    const data = after.blocks[0].data;
    if (data.type !== "image") throw new Error("image was replaced");
    expect(data.data.alt).toBe(""); expect(data.data.caption).toBe("Kept caption");
    await page.reload(); await expect(image.locator("img")).toBeVisible();
    await expect(image.locator("figcaption")).toHaveText("Kept caption");
  } finally { await deleteFixture(request, fixture); }
});
