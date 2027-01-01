import { actorHeaders, actorSession, hasTestIdentities } from "../support/officeIdentity.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { SceneElement, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, readArtifactRevision } from "../support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const multi = hasTestIdentities;
const create = test.extend<{ board: { id: string; read: () => Promise<{ revision: number; elements: SceneElement[] }> } }>({
  board: async ({ page, request }, use) => {
    const response = await request.post(base, { data: { kind: "whiteboard", title: "E2E 白板资料" } });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json();
    const read = async () => {
      const { artifact } = await (await request.get(base + "/" + id + "/snapshot")).json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "whiteboard") throw new Error("文件类型错误");
      return { revision: artifact.revision, elements: artifact.payload.data.elements };
    };
    try {
      await page.goto("/?doc=" + id);
      await expect(button(page, "一键插入流程图")).toBeVisible();
      await use({ id, read });
    } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
  },
});
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
async function tool(page: Page, name: string) {
  await button(page, "更多工具").click();
  await page.getByRole("menuitem", { name }).click();
}
async function grant(request: APIRequestContext, id: string, user: string, role: string | null) {
  const url = base + "/" + id + "/collaborators/" + user;
  const result = role ? await request.put(url, { data: { role } }) : await request.delete(url);
  expect(result.ok()).toBeTruthy();
}
const file = { name: "报价清单.csv", mimeType: "text/csv", buffer: Buffer.from("名称,数量\n铅笔,100") };

create("web cards validate, open, edit, lock and restore their original link without style leaks", async ({ page, request, board: { id, read } }) => {
  for (const [label, area] of [["链接卡片","插入链接卡片"],["在线文档","插入在线文档"]]) {
    for (const action of ["关闭","取消"]) {
      await tool(page, label);
      const dialog = page.getByRole("dialog");
      await dialog.getByRole("button", { name: action, exact:true }).click();
      await expect(dialog).toBeHidden();
      expect((await read()).revision).toBe(1);
      checkedControl("白板",area,action);
    }
  }
  await tool(page, "链接卡片");
  await page.getByLabel("显示名称").fill("接口说明 <预览>");
  await page.getByLabel("链接地址").fill("javascript:bad()");
  await button(page, "插入").click();
  await expect(page.getByRole("alert")).toContainText("HTTPS");
  expect(await read()).toEqual({ revision: 1, elements: [] });
  const url = "https://example.com/guide?x=1&y=2";
  await page.getByLabel("链接地址").fill(url);
  await button(page, "插入").click();
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{ typeId: "whiteboard.link", attrs: { title: "接口说明 <预览>", href: url } }] });
  const link = page.getByRole("link", { name: "打开链接" });
  await expect(link).toHaveAttribute("href", url);
  checkedControl("白板","主工具栏","更多工具");
  checkedControl("白板","更多工具","链接卡片⌘ / Ctrl K");
  for (const label of ["链接地址","显示名称","插入"]) checkedControl("白板","插入链接卡片",label);
  await page.context().route("https://example.com/**", route => route.fulfill({ contentType: "text/html; charset=utf-8", body: "<title>接口说明</title>" }));
  const opened = page.context().waitForEvent("page");
  await link.click();
  const tab = await opened;
  await expect(tab).toHaveTitle("接口说明");
  expect(await tab.evaluate(() => window.opener === null)).toBe(true);
  await tab.close();
  const dialog = page.getByRole("dialog", { name: "编辑链接卡片" });
  const original = await read();
  for (const dismiss of ["关闭", "取消"]) {
    await button(page, "编辑链接").click();
    await expect(dialog.getByLabel("链接地址")).toHaveValue(url);
    await dialog.getByLabel("链接地址").fill("https://example.org/cancelled");
    await dialog.getByRole("button", { name: dismiss, exact: true }).click();
    await expect(dialog).toBeHidden();
    expect(await read()).toEqual(original);
    checkedControl("白板", "编辑链接卡片", dismiss);
  }
  await button(page, "编辑链接").click();
  await expect(dialog.getByLabel("链接地址")).toHaveValue(url);
  await page.getByLabel("显示名称").fill("新版资料");
  await page.getByLabel("链接地址").fill("https://example.org/docs");
  await button(page, "保存").click();
  await expect.poll(read).toMatchObject({ revision: 3, elements: [{ attrs: { href: "https://example.org/docs", title: "新版资料" } }] });
  checkedControl("白板", "链接卡片属性", "编辑链接");
  for (const name of ["链接地址", "显示名称", "保存"]) checkedControl("白板", "编辑链接卡片", name);
  await button(page, "锁定").click();
  await expect(button(page, "编辑链接")).toBeDisabled();
  await expect.poll(() => readArtifactRevision(request, id)).toBe(4);
  await button(page, "撤销").click();
  await expect.poll(() => readArtifactRevision(request, id)).toBe(5);
  await button(page, "撤销").click();
  await expect.poll(() => readArtifactRevision(request, id)).toBe(6);
  await page.reload();
  await expect(link).toHaveAttribute("href", url);
  const html = await (await request.get(base + "/" + id + "/export/html")).text();
  expect(html).toContain("接口说明 &lt;预览&gt;");
  expect(html).toContain('href="https://example.com/guide?x=1&amp;y=2"');
});

create("the document picker stores only an id and each viewer resolves current permissions", async ({ page, browser, request, board: { id, read } }, info) => {
  const target = await createDocumentFixture(request, "设计评审 " + id.slice(0, 6));
  const name = "设计评审 " + id.slice(0, 6);
  try {
    await tool(page, "在线文档");
    const picker = page.getByRole("dialog", { name: "插入在线文档" });
    await picker.getByLabel("搜索在线文档").fill("内容不存在" + id);
    await expect(picker).toContainText("未找到匹配");
    await expect(button(page, "插入")).toBeDisabled();
    await picker.getByLabel("搜索在线文档").fill(name);
    await picker.getByRole("radio", { name }).check();
    await page.screenshot({ path: info.outputPath("picker.png") });
    await button(page, "插入").click();
    await expect.poll(read).toMatchObject({ revision: 2, elements: [{ typeId: "whiteboard.artifact", attrs: { targetId: target.artifactId } }] });
    expect((await read()).elements[0].attrs).toEqual({ targetId: target.artifactId });
    const card = page.getByRole("group", { name: "在线文档卡片" });
    await expect(card).toContainText(name);
    checkedControl("白板","更多工具","在线文档");
    for (const action of ["搜索在线文档","插入"]) checkedControl("白板","插入在线文档",action);
    const exported = await (await request.get(base + "/" + id + "/export/svg")).text();
    expect(exported).not.toContain(name);
    expect(exported).not.toContain(target.artifactId);
    const renamed = "新名称" + id.slice(0, 6);
    expect((await request.patch(base + "/" + target.artifactId, { data: { title: renamed } })).ok()).toBeTruthy();
    await page.reload();
    await expect(card).toContainText(renamed);
    if (multi) {
      await grant(request, id, "card-reader", "viewer");
      const reader = await browser.newPage(actorSession(actorHeaders("card-reader")));
      try {
        await reader.goto(page.url());
        await expect(reader.getByRole("main", { name: "只读白板" })).toBeVisible();
        await expect(reader.locator(".wb-card")).toContainText("暂无权限");
        await expect(reader.locator("body")).not.toContainText(renamed);
        await expect(reader.getByRole("link", { name: "打开文档" })).toHaveCount(0);
        await grant(request, target.artifactId, "card-reader", "viewer");
        await reader.reload();
        await expect(reader.locator(".wb-card")).toContainText(renamed);
        const opened = reader.context().waitForEvent("page");
        await reader.getByRole("link", { name: "打开文档" }).click();
        const doc = await opened;
        await expect(doc.locator(".document-reader header")).toContainText(renamed);
        await doc.close();
        await grant(request, target.artifactId, "card-reader", null);
        await reader.evaluate(() => window.dispatchEvent(new Event("focus")));
        await expect(reader.locator(".wb-card")).toContainText("暂无权限");
        await expect(reader.locator("body")).not.toContainText(renamed);
      } finally { await reader.close(); }
    }
    expect((await read()).revision).toBe(2);
  } finally { await deleteFixture(request, target); }
});

create("uploaded originals are retained by history, downloaded by readers and independently copied", async ({ page, browser, request, board: { id, read } }, info) => {
  const choosing = page.waitForEvent("filechooser");
  await tool(page, "上传本地文件");
  await (await choosing).setFiles([file, { ...file, name: "备份.csv" }]);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [
    { typeId: "whiteboard.attachment", attrs: { fileName: file.name, size: file.buffer.length } },
    { typeId: "whiteboard.attachment", attrs: { fileName: "备份.csv" } },
  ] });
  checkedControl("白板","更多工具","上传本地文件");
  const source = (await read()).elements[0];
  for (const patch of [{ fileName: "假冒.csv" }, { size: file.buffer.length + 1 }, { assetId: "unknown" }]) {
    const transactionId = crypto.randomUUID();
    const rejected = await request.post(base + "/" + id + "/transactions", {
      headers: { "if-match": '"2"', "x-transaction-id": transactionId },
      data: { protocolVersion: 1, artifactId: id, baseRevision: 2, transactionId, intentId: crypto.randomUUID(),
        actorId: "cards", origin: "local", commands: [{ commandId: crypto.randomUUID(), typeId: "whiteboard.updateElement",
          payload: { type: "updateElement", elementId: source.id, attrs: { ...source.attrs, ...patch } } }] },
    });
    expect(rejected.status()).toBe(400);
    expect(await rejected.text()).toContain("附件资源不存在或文件名、大小与上传记录不一致");
    expect((await read()).revision).toBe(2);
  }
  const asset = base + "/" + id + "/assets/" + source.attrs.assetId;
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 3, elements: [] });
  expect((await request.delete(asset)).ok()).toBeFalsy();
  await button(page, "重做").click();
  await expect.poll(() => readArtifactRevision(request, id)).toBe(4);
  await page.reload();
  const download = async (from: Page) => {
    const pending = from.waitForEvent("download");
    await from.getByRole("group", { name: "附件 " + file.name }).getByRole("button", { name: "下载" }).click();
    const saved = await pending;
    expect(saved.suggestedFilename()).toBe(file.name);
    expect(await readFile(await saved.path())).toEqual(file.buffer);
  };
  await download(page);
  await page.screenshot({ path: info.outputPath("attachments.png") });
  if (multi) {
    await grant(request, id, "file-reader", "viewer");
    const reader = await browser.newPage(actorSession(actorHeaders("file-reader")));
    try {
      await reader.goto(page.url());
      await download(reader);
      await grant(request, id, "file-reader", null);
      expect((await reader.request.get(asset, { headers: actorHeaders("file-reader") })).status()).toBe(403);
    } finally { await reader.close(); }
  }
  const result = await request.post(base + "/" + id + "/revisions/2/copy", { headers: { "x-transaction-id": crypto.randomUUID() } });
  expect(result.ok()).toBeTruthy();
  const copy = await result.json();
  try {
    const copyFile = await request.get(base + "/" + copy.id + "/assets/" + source.attrs.assetId);
    expect(await copyFile.body()).toEqual(file.buffer);
    await page.goto("/?doc=" + copy.id);
    await download(page);
  } finally { await deleteFixture(request, { artifactId: copy.id, revision: 1 }); }
});

create("a partial upload is rolled back before publishing the batch", async ({ page, request, board: { id, read } }) => {
  let count = 0;
  const deletions: number[] = [];
  page.on("response", response => {
    if (response.request().method() === "DELETE" && response.url().includes("/" + id + "/assets/")) {
      deletions.push(response.status());
    }
  });
  const assets = base + "/" + id + "/assets";
  await page.route("**/assets", route => {
    if (route.request().method() === "POST" && ++count === 3) return route.fulfill({ status: 503, json: { error: "模拟中断" } });
    return route.continue();
  });
  await page.getByLabel("白板本地文件").setInputFiles([
    file, { ...file, name: "明细.csv", buffer: Buffer.from("型号,价格\nA,42") }, { ...file, name: "丢失.csv" },
  ]);
  await expect(page.getByText(/插入文件失败/)).toBeVisible();
  expect(count).toBe(3);
  await expect.poll(() => deletions).toEqual([204, 204]);
  await expect.poll(async () => (await (await request.get(assets)).json()).assets).toEqual([]);
  expect(await read()).toEqual({ revision: 1, elements: [] });
  await page.getByLabel("白板本地文件").setInputFiles(file);
  await expect.poll(read).toMatchObject({ revision: 2, elements: [{ attrs: { fileName: file.name } }] });
});

create("losing access while choosing a document cancels insertion and refreshes the picker", async ({ browser, request, board: { id, read } }) => {
  test.skip(!multi, "Requires isolated editor and owner accounts");
  const name = "已撤回 " + id.slice(0, 6);
  const target = await createDocumentFixture(request, name);
  const editor = await browser.newPage(actorSession(actorHeaders("card-editor")));
  try {
    await grant(request, id, "card-editor", "editor");
    await grant(request, target.artifactId, "card-editor", "viewer");
    await editor.goto("/?doc=" + id + "&shared=1");
    await tool(editor, "在线文档");
    await editor.getByLabel("搜索在线文档").fill(name);
    await editor.getByRole("radio", { name }).check();
    await grant(request, target.artifactId, "card-editor", null);
    await button(editor, "插入").click();
    await expect(editor.getByRole("alert")).toContainText("无法访问");
    await expect(editor.getByRole("dialog")).toContainText("未找到匹配");
    await expect(button(editor, "插入")).toBeDisabled();
    expect(await read()).toEqual({ revision: 1, elements: [] });
  } finally {
    await editor.close();
    await deleteFixture(request, target);
  }
});

create("search covers each kind of card and honors current document titles", async ({ page, request, board: { read } }, info) => {
  const name = "产品设计评审纪要";
  const target = await createDocumentFixture(request, name);
  try {
    await page.keyboard.press("Control+k");
    await page.getByLabel("链接地址").fill("https://example.org/design");
    await page.getByLabel("显示名称").fill("品牌设计规范");
    await button(page, "插入").click();
    await expect.poll(read).toMatchObject({ revision: 2 });
    await tool(page, "在线文档");
    await page.getByLabel("搜索在线文档").fill(name);
    await page.getByRole("radio", { name }).check();
    await button(page, "插入").click();
    await expect.poll(read).toMatchObject({ revision: 3 });
    await page.getByLabel("白板本地文件").setInputFiles(file);
    await expect.poll(read).toMatchObject({ revision: 4 });
    await page.reload();
    await expect(page.locator(".wb-card")).toHaveCount(3);
    await expect(page.locator(".wb-card").filter({ hasText: name })).toBeVisible();
    await button(page, "更多工具").click();
    await expect(page.getByRole("menuitem", { name: "上传本地文件" })).toBeVisible();
    const menu = page.locator('[aria-label="白板更多工具"]');
    await expect(menu).toBeInViewport();
    await menu.evaluate(async el => {
      const animations = el.getAnimations({ subtree: true }).concat(el.parentElement?.getAnimations() ?? []);
      await Promise.allSettled(animations.map(animation => animation.finished));
    });
    await page.screenshot({ path: info.outputPath("cards.png") });
    await page.keyboard.press("Escape");
    await page.keyboard.press("Control+f");
    for (const [term, count] of [["设计", "1/2"], ["报价清单", "1/1"], ["example.org", "1/1"]]) {
      await page.getByLabel("查找画布文字").fill(term);
      await expect(page.locator(".wb-find-bar output")).toHaveText(count);
    }
    expect((await read()).revision).toBe(4);
  } finally { await deleteFixture(request, target); }
});

create("mixed file drops reserve picture space and undo together", async ({ page, board: { read } }) => {
  const area = page.getByLabel("白板画布", { exact: true });
  const box = (await area.boundingBox())!;
  const files = await page.evaluateHandle(async () => {
    const dt = new DataTransfer();
    const canvas = document.createElement("canvas");
    canvas.width = 520;
    canvas.height = 360;
    const blob = await new Promise<Blob>(resolve => canvas.toBlob(b => resolve(b!)));
    dt.items.add(new File(["sample"], "清单.txt", { type: "text/plain" }));
    dt.items.add(new File([blob], "封面.png", { type: "image/png" }));
    return dt;
  });
  await area.dispatchEvent("drop", { dataTransfer: files, clientX: box.x + 600, clientY: box.y + 320 });
  await expect.poll(read).toMatchObject({ revision: 2, elements: [
    { typeId: "whiteboard.attachment", attrs: { fileName: "清单.txt" } },
    { typeId: "whiteboard.image", attrs: { alt: "封面.png" } },
  ] });
  const [card, picture] = (await read()).elements.map(el => el.transform);
  expect(card.y >= picture.y + picture.height || card.y + card.height <= picture.y).toBe(true);
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 3, elements: [] });
});

create("locked cards cannot be reordered or cut and unlocked duplicates retain the file reference", async ({ page, board: { read } }) => {
  await page.getByLabel("白板本地文件").setInputFiles(file);
  await expect.poll(read).toMatchObject({ revision: 2 });
  const original = (await read()).elements[0];
  const props = page.getByRole("toolbar", { name: "对象属性浮窗" });
  const more = props.getByRole("button", { name: "更多操作" });
  const item = (name: string) => page.getByRole("menuitem", { name });
  await more.click();
  await item("复制副本").click();
  await expect.poll(read).toMatchObject({ revision: 3, elements: [
    original, { attrs: { assetId: original.attrs.assetId, fileName: file.name, locked: false } },
  ] });
  const copy = (await read()).elements[1];
  expect(copy.id).not.toBe(original.id);
  await button(page, "锁定").click();
  await expect.poll(read).toMatchObject({ revision: 4, elements: [original, { id: copy.id, attrs: { locked: true } }] });
  await expect(props.getByRole("button", { name: "删除" })).toBeDisabled();
  await more.click();
  for (const label of ["移到顶层", "上移一层", "下移一层", "移到底层", "删除对象"]) {
    await expect(item(label)).toBeDisabled();
  }
  await page.keyboard.press("Escape");
  const card = page.locator(".wb-node--attachment.is-locked .wb-card");
  await card.click({ button: "right" });
  for (const label of ["剪切", "复制样式", "移到底层", "删除"]) await expect(item(label)).toBeDisabled();
  await page.keyboard.press("Escape");
  await page.keyboard.press("Control+a");
  await expect(button(page, "左对齐")).toBeDisabled();
  await page.keyboard.press("Control+x");
  await expect(page.locator(".wb-card")).toHaveCount(2);
  await page.keyboard.press("Escape");
  await card.click();
  await button(page, "解锁").click();
  await expect.poll(read).toMatchObject({ revision: 5, elements: [original, copy] });
  await more.click();
  await item("移到底层").click();
  await expect.poll(read).toMatchObject({ revision: 6, elements: [copy, original] });
  await props.getByRole("button", { name: "删除" }).click();
  await expect.poll(read).toEqual({ revision: 7, elements: [original] });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 8, elements: [copy, original] });
});
