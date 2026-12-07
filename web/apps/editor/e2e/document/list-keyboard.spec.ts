import { expect, test, type APIRequestContext } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const value = await response.json() as SnapshotEnvelope;
  if (value.artifact.payload.kind !== "document") throw new Error("not document");
  return { revision: value.artifact.revision, model: value.artifact.payload.data };
}

async function seed(request: APIRequestContext, id: string, kind: "todo" | "quote" | "list") {
  const current = await snapshot(request, id);
  const blockId = current.model.root[0];
  const commands: DocumentCommand[] = [{ type: "replaceBlockText", blockId, content: { text: kind.toUpperCase(), runs: [] } }];
  if (kind === "list") commands.push({ type: "setBlockPresentation", blockId, patch: { list: { kind: "bullet", level: 0 } } });
  else commands.push({ type: "convertBlock", blockId, kind: { type: kind } });
  if (kind === "todo") commands.push({ type: "setTodoChecked", blockId, checked: true });
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${current.revision}"`, "x-transaction-id": transactionId },
    data: { protocolVersion: 1, artifactId: id, baseRevision: current.revision, transactionId, intentId: crypto.randomUUID(), actorId: "keyboard-fixture", origin: "local", commands: commands.map(payload => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })) },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  return (await snapshot(request, id)).model;
}

test("todo Enter creates an unchecked item, empty Enter exits only that item, and each undo is atomic", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E todo Enter");
  try {
    const before = await seed(request, fixture.artifactId, "todo");
    await openDocument(page, fixture.artifactId);
    await expect(page.locator(".block-row__content").first()).toHaveText("TODO");
    await page.locator(".block-row__content").first().click();
    await page.locator(".block-row__content").first().press("ControlOrMeta+ArrowRight");
    await page.keyboard.press("Enter");
    await expect(page.locator(".block-row--todo")).toHaveCount(2);
    await expect(page.getByRole("checkbox").nth(1)).not.toBeChecked();
    await expect(page.locator(".block-row__content").last()).toBeFocused();
    await expect(page.locator(".block-row__content")).toHaveText(["TODO", ""]);
    await page.keyboard.press("Enter");
    await expect(page.locator(".block-row")).toHaveCount(2);
    await expect(page.locator(".block-row--todo")).toHaveCount(1);
    await expect(page.locator(".block-row--todo .block-row__content")).toHaveText("TODO");
    await expect(page.getByRole("checkbox")).toBeChecked();
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(page.locator(".block-row--todo")).toHaveCount(2);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await snapshot(request, fixture.artifactId)).model).toEqual(before);
    await page.reload();
    await expect(page.locator(".block-row--todo")).toHaveCount(1);
    await expect(page.locator(".block-row__content")).toHaveText("TODO");
  } finally { await deleteFixture(request, fixture); }
});

test("repeated blank Enter in a quote keeps the preceding text quoted", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E quote Enter");
  try {
    await seed(request, fixture.artifactId, "quote");
    await openDocument(page, fixture.artifactId);
    await expect(page.locator(".block-row__content").first()).toHaveText("QUOTE");
    await page.locator(".block-row__content").first().click();
    await page.locator(".block-row__content").first().press("ControlOrMeta+ArrowRight");
    await page.keyboard.press("Enter");
    await page.keyboard.press("Enter");
    await expect(page.locator(".block-row--quote .block-row__content")).toContainText("QUOTE");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const persisted = (await snapshot(request, fixture.artifactId)).model;
    expect(persisted.blocks[0].kind.type).toBe("quote");
    expect(persisted.blocks[0].content?.text).toContain("QUOTE");
    await page.reload();
    await expect(page.locator(".block-row--quote .block-row__content")).toContainText("QUOTE");
  } finally { await deleteFixture(request, fixture); }
});

test("list Tab inserts a literal tab mid-paragraph and changes list indentation only at the start", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E list Tab");
  try {
    await seed(request, fixture.artifactId, "list");
    await openDocument(page, fixture.artifactId);
    const content = page.locator(".block-row__content").first();
    await expect(content).toHaveText("LIST");
    await content.click();
    await content.press("ControlOrMeta+ArrowRight");
    await page.keyboard.press("Tab");
    await expect.poll(() => content.textContent()).toBe("LIST\t");
    await content.press("ControlOrMeta+ArrowLeft");
    await page.keyboard.press("Tab");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await snapshot(request, fixture.artifactId)).model.blocks[0].presentation).toMatchObject({ list: { kind: "bullet", level: 1 }, indentStart: 1 });
    await page.keyboard.press("Shift+Tab");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    expect((await snapshot(request, fixture.artifactId)).model.blocks[0].presentation).toMatchObject({ list: { kind: "bullet", level: 0 }, indentStart: 0 });
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await snapshot(request, fixture.artifactId)).model.blocks[0].presentation.list?.level).toBe(1);
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(async () => (await snapshot(request, fixture.artifactId)).model.blocks[0].presentation.list?.level).toBe(0);
    await page.reload();
    await expect.poll(() => content.textContent()).toBe("LIST\t");
  } finally { await deleteFixture(request, fixture); }
});
