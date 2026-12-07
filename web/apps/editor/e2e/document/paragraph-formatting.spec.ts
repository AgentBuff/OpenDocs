import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";

async function model(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const snapshot = await response.json() as SnapshotEnvelope;
  if (snapshot.artifact.payload.kind !== "document") throw new Error("not document");
  return { revision: snapshot.artifact.revision, model: snapshot.artifact.payload.data };
}

async function seed(request: APIRequestContext, id: string, mixed = false, count = 3) {
  const current = await model(request, id);
  const first = current.model.blocks[0];
  const commands: DocumentCommand[] = [
    { type: "replaceBlockText", blockId: first.id, content: { text: "first paragraph", runs: [] } },
    { type: "insertBlock", block: { ...first, id: "middle-empty", content: { text: "", runs: [] } }, index: 1 },
    { type: "insertBlock", block: { ...first, id: "last", content: { text: "last paragraph", runs: [] } }, index: 2 },
  ];
  if (mixed) commands.push(
    { type: "convertBlock", blockId: first.id, kind: { type: "heading", level: 2 } },
    { type: "setBlockPresentation", blockId: "middle-empty", patch: { list: { kind: "bullet", level: 2 } } },
    { type: "convertBlock", blockId: "last", kind: { type: "todo" } },
  );
  for (let index = 3; index < count; index++) commands.push({ type: "insertBlock", block: { ...first, id: `extra-${index}`, content: { text: `paragraph ${index}`, runs: [] } }, index });
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "paragraph-fixture", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await model(request, id)).model;
}

async function selectParagraphs(page: Page, lastOffset = 2) {
  await page.locator(".block-row__content").first().focus();
  await page.locator(".block-row__content").first().evaluate((element, lastOffset) => {
    const first = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
    const lastRoot = document.querySelectorAll(".block-row__content")[2];
    const last = document.createTreeWalker(lastRoot, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange(); range.setStart(first, 1); range.setEnd(last, lastOffset);
    window.getSelection()?.removeAllRanges(); window.getSelection()?.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  }, lastOffset);
}

test("cross-paragraph alignment includes empty paragraphs and one undo restores all", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E paragraph alignment");
  try {
    const before = await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await selectParagraphs(page);
    await page.getByRole("button", { name: "居中对齐", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["center", "center", "center"]);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(before);
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["center", "center", "center"]);
    await page.reload();
    await expect(page.locator(".block-row__content").first()).toHaveCSS("text-align", "center");
  } finally { await deleteFixture(request, fixture); }
});

for (const kind of ["list", "todo"] as const) {
  test(`mixed selected paragraphs become ${kind} with a single complete undo`, async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, `E2E paragraph ${kind}`);
    try {
      const before = await seed(request, fixture.artifactId, true);
      await openDocument(page, fixture.artifactId);
      await selectParagraphs(page);
      await page.getByRole("button", { name: kind === "list" ? "编号列表" : "待办事项", exact: true }).click();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const after = (await model(request, fixture.artifactId)).model;
      expect(after.blocks.map(block => block.kind.type)).toEqual(Array(3).fill(kind === "list" ? "paragraph" : "todo"));
      expect(after.blocks.map(block => block.presentation.list?.kind ?? null)).toEqual(Array(3).fill(kind === "list" ? "ordered" : null));
      expect(after.blocks.map(block => block.content)).toEqual(before.blocks.map(block => block.content));
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(before);
      await page.getByRole("button", { name: "重做", exact: true }).click();
      await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(after);
      await page.reload();
      await expect(page.locator(kind === "list" ? ".block-row__list-marker" : ".block-row--todo")).toHaveCount(3);
    } finally { await deleteFixture(request, fixture); }
  });
}

test("a range ending at the next paragraph start leaves that paragraph unchanged", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E paragraph terminal edge");
  try {
    await seed(request, fixture.artifactId);
    await openDocument(page, fixture.artifactId);
    await selectParagraphs(page, 0);
    await page.getByRole("button", { name: "右对齐", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).model.blocks.map(block => block.presentation.align)).toEqual(["right", "right", "left"]);
  } finally { await deleteFixture(request, fixture); }
});

test("consecutive list, alignment and todo actions retain the same cross-paragraph selection", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E consecutive paragraph formats");
  try {
    await seed(request, fixture.artifactId, true);
    await openDocument(page, fixture.artifactId);
    await selectParagraphs(page);
    for (const name of ["编号列表", "居中对齐", "待办事项"]) {
      await page.getByRole("button", { name, exact: true }).click();
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    }
    expect((await model(request, fixture.artifactId)).model.blocks.map(block => [block.kind.type, block.presentation.align, block.presentation.list])).toEqual(Array.from({ length: 3 }, () => ["todo", "center", null]));
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model.blocks.map(block => [block.kind.type, block.presentation.align, block.presentation.list?.kind])).toEqual(Array.from({ length: 3 }, () => ["paragraph", "center", "ordered"]));
  } finally { await deleteFixture(request, fixture); }
});

test("logical Select All formats unmounted paragraphs and restores them with one undo", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E whole document paragraph format");
  try {
    const before = await seed(request, fixture.artifactId, false, 250);
    await openDocument(page, fixture.artifactId);
    expect(await page.locator(".block-row__content").count()).toBeLessThan(250);
    await page.locator(".block-row__content").first().press("ControlOrMeta+a");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    await page.getByRole("button", { name: "居中对齐", exact: true }).click();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await model(request, fixture.artifactId)).model.blocks.every(block => block.presentation.align === "center")).toBe(true);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await model(request, fixture.artifactId)).model).toEqual(before);
  } finally { await deleteFixture(request, fixture); }
});
