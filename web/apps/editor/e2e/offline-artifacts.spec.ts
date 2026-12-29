import { expect, test, type Page } from "@playwright/test";
import { deleteFixture } from "./support/fixtures.js";
import { controlOfflineNetwork } from "./support/offlineNetwork.js";

import { origin, create, prepare, commit, editor, read, type Kind } from "./support/offlineEditors.js";
import { verifyOfflinePanel } from "./support/offlineDraft.js";

function content(page: Page, kind: Kind) {
  return page.locator(kind === "presentation" ? ".presentation-studio__stage .presentation-studio__paragraph" : kind === "mindmap" ? ".mindmap-node" : ".wb-canvas [data-element-id]").first();
}

for (const kind of ["presentation", "mindmap", "whiteboard"] as const) {
  test(`${kind}: offline semantic edits survive a reload and synchronize exactly once`, async ({ page, request, context }) => {
    const id = await create(request, kind), text = `offline ${kind} retained`;
    const network = await controlOfflineNetwork(context);
    try {
      await prepare(page, request, id, kind); const revision = (await read(request, id)).artifact.revision;
      await network.setOffline(true); await editor(page, kind).fill(text); await commit(page, kind);
      await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
      await page.reload({ waitUntil: "domcontentloaded" });
      await expect(content(page, kind)).toContainText(text);
      await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
      await verifyOfflinePanel(page, id, kind, text, revision + 1);
      expect(network.blocked.length).toBeGreaterThan(0);
      expect((await read(request, id)).artifact.revision).toBe(revision);
      await network.setOffline(false);
      await expect.poll(async () => JSON.stringify((await read(request, id)).artifact.payload.data)).toContain(text);
      await expect(page.getByLabel("离线同步")).toHaveCount(0);
      expect((await read(request, id)).artifact.revision).toBe(revision + 1);
      await page.reload(); await expect(content(page, kind)).toContainText(text);
    } finally { await network.setOffline(false); await deleteFixture(request, { artifactId: id, revision: 1 }); }
  });
  test(`${kind}: unblurred input reopens after an offline reload without writing a domain transaction`, async ({ page, request, context }) => {
    const id = await create(request, kind), text = `unblurred ${kind} input`;
    const network = await controlOfflineNetwork(context);
    try {
      await prepare(page, request, id, kind); const revision = (await read(request, id)).artifact.revision;
      await network.setOffline(true); await editor(page, kind).fill(text); await page.reload({ waitUntil: "domcontentloaded" });
      await expect(editor(page, kind)).toBeVisible();
      if (kind === "mindmap") await expect(editor(page, kind)).toHaveText(text); else await expect(editor(page, kind)).toHaveValue(text);
      if (kind === "whiteboard") await expect(editor(page, kind)).toBeFocused();
      expect(network.blocked.length).toBeGreaterThan(0);
      expect((await read(request, id)).artifact.revision).toBe(revision);
      await network.setOffline(false); await commit(page, kind);
      await expect.poll(async () => JSON.stringify((await read(request, id)).artifact.payload.data)).toContain(text);
    } finally { await network.setOffline(false); await deleteFixture(request, { artifactId: id, revision: 1 }); }
  });
}

test("whiteboard shapes move through semantic transactions and support undo/redo", async ({ page, request }) => {
  const id = await create(request, "whiteboard");
  try {
    await page.goto(`/?doc=${id}`);
    const canvas = page.getByLabel("白板画布", { exact: true });
    await expect(canvas).toBeVisible();
    await page.keyboard.press("r");
    await canvas.click();
    await page.getByLabel("图形文字").blur();
    const shape = canvas.locator("[data-element-id]"); await expect(shape).toHaveCount(1);
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    const before = await shape.boundingBox(); expect(before).not.toBeNull();
    await page.mouse.move(before!.x + 30, before!.y + 30); await page.mouse.down(); await page.mouse.move(before!.x + 130, before!.y + 80); await page.mouse.up();
    await expect.poll(async () => (await shape.boundingBox())?.x).toBeCloseTo(before!.x + 100, 0);
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await shape.boundingBox())?.x).toBeCloseTo(before!.x, 0);
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(async () => (await shape.boundingBox())?.x).toBeCloseTo(before!.x + 100, 0);
    await page.reload(); await expect(shape).toBeVisible();
    await expect.poll(async () => (await shape.boundingBox())?.x).toBeCloseTo(before!.x + 100, 0);
  } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
});

test("whiteboard retries a lost acknowledgement with the original transaction after reload", async ({ page, request }) => {
  const id = await create(request, "whiteboard");
  try {
    await prepare(page, request, id, "whiteboard"); const revision = (await read(request, id)).artifact.revision;
    const transactionIds: string[] = []; let delivered = false;
    await page.route("**/transactions", async route => {
      const envelope = route.request().postDataJSON() as { transactionId: string; commands: Array<{ typeId: string }> };
      if (!envelope.commands.some(command => command.typeId === "whiteboard.updateElement")) { await route.continue(); return; }
      transactionIds.push(envelope.transactionId);
      if (!delivered) { const result = await route.fetch(); expect(result.ok()).toBeTruthy(); delivered = true; }
      await route.fulfill({ status: 503, contentType: "application/json", body: JSON.stringify({ message: "acknowledgement unavailable" }) });
    });
    await editor(page, "whiteboard").fill("saved once despite lost ACK"); await commit(page, "whiteboard");
    await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
    expect((await read(request, id)).artifact.revision).toBe(revision + 1);
    const attemptsBeforeReload = transactionIds.length;
    await page.reload(); await expect(content(page, "whiteboard")).toContainText("saved once despite lost ACK");
    // A retry in the first page can already be the second request. Keep intercepting
    // until the reloaded session itself has failed to synchronize and offers retry.
    await expect.poll(() => transactionIds.length).toBeGreaterThan(attemptsBeforeReload);
    const retry = page.getByRole("button", { name: "重试同步" });
    await expect(retry).toBeEnabled();
    expect(new Set(transactionIds).size).toBe(1);
    await page.unroute("**/transactions"); await retry.click();
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    expect((await read(request, id)).artifact.revision).toBe(revision + 1);
  } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
});

test("a recovered whiteboard input cannot silently overwrite remote text, and Escape discards the next draft", async ({ page, request }) => {
  const id = await create(request, "whiteboard");
  const field = editor(page, "whiteboard");
  try {
    await prepare(page, request, id, "whiteboard");
    await field.fill("本机未提交");
    const { artifact } = await read(request, id);
    const [element] = (artifact.payload.data as { elements: { id: string; attrs: Record<string, unknown> }[] }).elements;
    const transactionId = crypto.randomUUID();
    const update = await request.post(`${origin}/${id}/transactions`, {
      headers: { "if-match": `"${artifact.revision}"`, "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1, artifactId: id, baseRevision: artifact.revision, transactionId,
        intentId: crypto.randomUUID(), actorId: "peer", origin: "local",
        commands: [{ commandId: crypto.randomUUID(), typeId: "whiteboard.updateElement",
          payload: { type: "updateElement", elementId: element.id, attrs: { ...element.attrs, text: "远端已提交" } } }],
      },
    });
    expect(update.ok(), await update.text()).toBeTruthy();
    await page.reload();
    await expect(field).toHaveValue("本机未提交");
    const adopt = page.getByRole("button", { name: "采用远端文字" });
    await expect(adopt).toBeVisible();
    await field.blur();
    await expect(field).toHaveValue("本机未提交");
    await adopt.click();
    await expect(content(page, "whiteboard")).toHaveText("远端已提交");
    await page.locator(".wb-node--text").dblclick();
    await field.fill("准备取消");
    await field.press("Escape");
    await expect(field).toHaveCount(0);
    await page.reload();
    await expect(content(page, "whiteboard")).toHaveText("远端已提交");
    await expect(field).toHaveCount(0);
    expect((await read(request, id)).artifact.revision).toBe(artifact.revision + 1);
  } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
});
