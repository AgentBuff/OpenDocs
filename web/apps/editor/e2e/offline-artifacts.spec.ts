import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import { deleteFixture } from "./support/fixtures.js";
import { controlOfflineNetwork } from "./support/offlineNetwork.js";

type Kind = "presentation" | "mindmap" | "whiteboard";
const origin = "http://127.0.0.1:8788/api/artifacts";
async function read(request: APIRequestContext, id: string) {
  const response = await request.get(`${origin}/${id}/snapshot`); expect(response.ok()).toBeTruthy();
  return await response.json() as { artifact: { revision: number; payload: { data: unknown } } };
}
async function create(request: APIRequestContext, kind: Kind) {
  const response = await request.post(origin, { data: { kind, title: `E2E offline ${kind}` } }); expect(response.ok()).toBeTruthy();
  return (await response.json() as { id: string }).id;
}
function editor(page: Page, kind: Kind) {
  return kind === "presentation" ? page.getByLabel("编辑文本对象") : page.getByRole("textbox", { name: kind === "mindmap" ? "主题文字" : "白板文字", exact: true });
}
async function prepare(page: Page, request: APIRequestContext, id: string, kind: Kind) {
  page.on("dialog", dialog => { void dialog.accept(); });
  await page.goto(`/?doc=${id}`);
  if (kind === "presentation") {
    await page.getByRole("button", { name: "创建首张幻灯片" }).click();
    await page.getByRole("button", { name: "文本框", exact: true }).first().click();
    await page.locator(".presentation-studio__node").filter({ hasText: "双击输入文本" }).dblclick();
  } else if (kind === "mindmap") await page.getByRole("button", { name: "新建中心节点" }).click();
  else await page.getByRole("button", { name: "添加文字", exact: true }).click();
  await expect(editor(page, kind)).toBeVisible();
  await expect.poll(async () => JSON.stringify((await read(request, id)).artifact.payload.data)).toContain(kind === "presentation" ? "双击输入文本" : kind === "mindmap" ? "中心" : "双击编辑文字");
  await expect(page.getByLabel("离线同步")).toHaveCount(0);
  await expect(page.locator("html")).toHaveAttribute("data-offline-shell", "ready");
}
async function commit(page: Page, kind: Kind) {
  if (kind === "whiteboard") await editor(page, kind).blur();
  else await editor(page, kind).press(kind === "presentation" ? "ControlOrMeta+Enter" : "Enter");
}
function content(page: Page, kind: Kind) {
  return page.locator(kind === "presentation" ? ".presentation-studio__stage .presentation-studio__paragraph" : kind === "mindmap" ? ".mindmap-node" : ".wb-element").first();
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
    await page.goto(`/?doc=${id}`); await page.getByRole("button", { name: "矩形", exact: true }).click();
    const shape = page.getByRole("group", { name: "矩形", exact: true }); await expect(shape).toBeVisible();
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
    await page.reload(); await expect(content(page, "whiteboard")).toContainText("saved once despite lost ACK");
    await expect.poll(() => transactionIds.length).toBeGreaterThanOrEqual(2);
    expect(new Set(transactionIds).size).toBe(1);
    await page.unroute("**/transactions"); await page.getByRole("button", { name: "重试同步" }).click();
    await expect(page.getByLabel("离线同步")).toHaveCount(0);
    expect((await read(request, id)).artifact.revision).toBe(revision + 1);
  } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
});
