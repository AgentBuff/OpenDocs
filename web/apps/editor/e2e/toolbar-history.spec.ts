import { verifyRevisionFilters, markRestore } from "./support/revisionFilters.js";
import { checkedControl } from "./support/toolbarChecks.js";
const editors: Record<string, string> = { mindmap: "思维导图", presentation: "幻灯片", whiteboard: "白板", spreadsheet: "表格" };

import { readFile } from "node:fs/promises";
import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "./support/fixtures.js";

for (const kind of ["presentation", "mindmap", "whiteboard"] as const) {
  test(`${kind} toolbar creation, undo and redo persist through reload`, async ({ page, request }) => {
    const api = "http://127.0.0.1:8788/api/artifacts";
    const response = await request.post(api, { data: { kind, title: "E2E toolbar history" } });
    expect(response.ok()).toBeTruthy();
    const { id, version } = await response.json() as { id: string; version: number };
    const snapshot = async () => {
      const result = await request.get(`${api}/${id}/snapshot`);
      expect(result.ok()).toBeTruthy();
      const { artifact } = await result.json() as SnapshotEnvelope;
      const { payload } = artifact;
      if (payload.kind !== kind) throw new Error("编辑器文件类型不一致");
      const objects = payload.kind === "presentation" ? payload.data.slides
        : payload.kind === "mindmap" ? payload.data.nodes : payload.data.elements;
      return { revision: artifact.revision, ids: objects.map(item => item.id) };
    };
    const undo = page.getByRole("button", { name: "撤销", exact: true });
    const redo = page.getByRole("button", { name: "重做", exact: true });
    const checkView = async (count: number) => {
      if (kind === "presentation") {
        await expect(page.locator(".presentation-studio__navigator-title span").last()).toHaveText(String(count));
      } else {
        const visibleObjects = page.locator(kind === "mindmap" ? ".mindmap-node" : ".wb-canvas [data-element-id]");
        await expect(visibleObjects).toHaveCount(count);
      }
    };
    try {
      await page.goto(`/?doc=${id}`);
      await expect(undo).toBeDisabled();
      expect(await snapshot()).toEqual({ revision: version, ids: [] });
      if (kind === "presentation") {
        await page.getByRole("button", { name: "创建首张幻灯片", exact: true }).click();
      } else if (kind === "mindmap") {
        await page.getByRole("button", { name: "收起工具栏" }).click();
        await page.getByRole("button", { name: /展开工具栏/ }).click();
        await page.getByRole("button", { name: "中心主题", exact: true }).click();
        await expect(page.locator(".mindmap-node")).toBeVisible();
        await page.keyboard.press("Escape");
        await page.getByRole("button", { name: "大纲模式" }).click();
        await expect(page.getByRole("tree", { name: "大纲节点树" }).getByRole("treeitem")).toHaveCount(1);
        await page.getByRole("button", { name: "思维导图", exact: true }).click();
      } else {
        const templates = page.getByRole("button", { name: "一键插入流程图" });
        await expect(templates).toBeVisible();
        await page.getByRole("button", { name: "文本 (T)", exact: true }).click();
        await expect(templates).toBeHidden();
        await page.getByLabel("白板画布", { exact: true }).click();
        const editor = page.getByRole("textbox", { name: "白板文字" });
        await expect(editor).toBeVisible();
        await editor.blur();
      }
      await checkView(1);
      await expect.poll(snapshot).toEqual({ revision: version + 1, ids: [expect.any(String)] });
      const created = await snapshot();
      await undo.click();
      await checkView(0);
      if (kind === "whiteboard") await expect(page.getByRole("button", { name: "一键插入流程图" })).toBeVisible();
      await expect.poll(snapshot).toEqual({ revision: version + 2, ids: [] });
      await redo.click();
      const restored = { revision: version + 3, ids: created.ids };
      await expect.poll(snapshot).toEqual(restored);
      await page.reload();
      await checkView(1);
      expect(await snapshot()).toEqual(restored);
      const area = kind === "whiteboard" ? "视图与历史" : kind === "mindmap" ? "主工具栏" : "开始";
      for (const label of ["撤销", "重做"]) checkedControl(editors[kind], area, label);
      if (kind === "mindmap") {
        for (const label of ["大纲模式", "收起工具栏"]) checkedControl("思维导图", "主工具栏", label);
      } else if (kind === "presentation") checkedControl("幻灯片", "开始", "创建首张幻灯片");
      else checkedControl("白板", "主工具栏", "文本 (T)");
      await nameAndRestore(page, kind, version);
      await expect.poll(snapshot).toEqual({ revision: version + 4, ids: [] });
      await checkView(0);
      await undo.click();
      await expect.poll(snapshot).toEqual({ revision: version + 5, ids: created.ids });
      await checkView(1);
      await redo.click();
      await expect.poll(snapshot).toEqual({ revision: version + 6, ids: [] });
      await page.reload();
      await checkView(0);
      await verifyHistoricalCopy(page, request, kind, id, version + 1, () => checkView(1));
    } finally {
      await deleteFixture(request, { artifactId: id, revision: version });
    }
  });
}

async function nameAndRestore(page: import("@playwright/test").Page, kind: string, version: number) {
  await page.getByRole("button", { name: ["whiteboard", "mindmap"].includes(kind) ? "文件菜单" : "文件", exact: true }).click();
  await page.getByRole("menuitem", { name: "保存版本", exact: true }).click();
  const drawer = page.getByRole("dialog", { name: "历史版本" });
  const click = (name: string) => drawer.getByRole("button", { name, exact: true }).click();
  await expect(drawer.getByRole("textbox", { name: "版本名称" })).toBeVisible();
  await click("取消");
  await drawer.getByRole("button", { name: new RegExp(`^版本 ${version} `) }).click();
  await click("命名版本");
  await drawer.getByRole("textbox", { name: "版本名称" }).fill("空白底稿");
  await click("保存名称");
  await expect(drawer.locator("small")).toHaveText("空白底稿");
  await verifyRevisionFilters(drawer, editors[kind], version, "空白底稿");
  if (kind !== "spreadsheet") {
    for (const action of ["undo", "redo"]) {
      await drawer.getByLabel("版本操作").selectOption(action);
      await expect(drawer.getByRole("listitem")).toHaveCount(1);
      await expect(drawer.getByRole("listitem")).toContainText(action === "undo" ? "撤销" : "重做");
    }
    await click("重置筛选");
  }
  await click("已命名版本");
  await expect(drawer.getByRole("listitem")).toHaveCount(1);
  await drawer.getByRole("button", { name: /空白底稿/ }).click();
  // The first revision of a new deck contains no slides. The server must
  // reject it, and exporting the next (non-current) revision must still work.
  const downloadableVersion = kind === "presentation" ? version + 1 : version;
  const selectVersion = (n: number) => drawer.getByRole("button", { name: new RegExp(`^版本 ${n} `) }).click();
  if (kind === "presentation") {
    const rejected = page.waitForResponse(r => r.url().endsWith("/export/pptx?version=" + version));
    await click("下载此版");
    expect((await rejected).status()).toBe(400);
    await expect(drawer.getByRole("alert")).toContainText("请至少添加一张幻灯片后再导出 PPTX");
    await click("全部版本");
    await selectVersion(downloadableVersion);
  }
  const download = page.waitForEvent("download", { timeout: 8000 });
  await click("下载此版");
  const file = await download;
  const extension = kind === "spreadsheet" ? "xlsx" : kind === "presentation" ? "pptx" : kind === "mindmap" ? "mindmap.json" : "whiteboard.json";
  expect(file.suggestedFilename().endsWith(`版本${downloadableVersion}.${extension}`)).toBe(true);
  const bytes = await readFile(await file.path());
  if (kind === "whiteboard") expect(JSON.parse(bytes.toString()).elements).toEqual([]);
  else if (kind === "mindmap") expect(JSON.parse(bytes.toString()).model.nodes).toEqual([]);
  else expect(bytes.subarray(0, 2).toString()).toBe("PK");
  if (kind === "presentation") await selectVersion(version);
  await click("恢复此版");
  await click("取消");
  await expect(drawer.getByRole("button", { name: "确认恢复" })).toHaveCount(0);
  await click("恢复此版");
  await click("确认恢复");
  await click("全部版本");
  await expect(drawer).toContainText("（当前）");
  await drawer.getByLabel("版本操作").selectOption("restore");
  await expect(drawer.getByRole("listitem")).toHaveCount(1);
  await expect(drawer.getByRole("listitem")).toContainText("从版本 " + version + " 恢复");
  await expect(drawer.getByRole("listitem")).toContainText("修订人 dev-user");
  markRestore(editors[kind]);
  await click("关闭历史版本");
  checkedControl(editors[kind], "顶栏", ["whiteboard", "mindmap"].includes(kind) ? "文件菜单" : "文件");
  checkedControl(editors[kind], "文件菜单", "保存版本");
  for (const label of ["全部版本", "已命名版本"]) checkedControl(editors[kind], "历史版本 · 筛选", label);
  for (const label of ["版本名称", "取消", "保存名称"]) checkedControl(editors[kind], "历史版本 · 命名", label);
}

test("spreadsheet named revision can be restored, undone and redone", async ({ page, request }) => {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const response = await request.post(api, { data: { kind: "spreadsheet", title: "E2E named revision" } });
  const { id } = await response.json();
  try {
    await page.goto(`/?doc=${id}`);
    const cell = page.locator("[data-cell='0:0']");
    await expect(cell).toBeVisible();
    const read = async () => (await (await request.get(`${api}/${id}/snapshot`)).json()).artifact;
    const initial = await read();
    await cell.dblclick();
    const input = page.locator("input.ss-grid__editor");
    await input.fill("新值");
    await input.press("Enter");
    await expect.poll(async () => (await read()).revision).toBe(initial.revision + 1);
    const changed = await read();
    await nameAndRestore(page, "spreadsheet", initial.revision);
    await expect.poll(read).toEqual({ ...initial, revision: initial.revision + 2 });
    await expect(cell).toHaveText("");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(read).toEqual({ ...changed, revision: initial.revision + 3 });
    await expect(cell).toHaveText("新值");
    await page.getByRole("button", { name: "重做", exact: true }).click();
    await expect.poll(read).toEqual({ ...initial, revision: initial.revision + 4 });
    await page.reload();
    await expect(cell).toHaveText("");
    for (const label of ["撤销", "重做"]) checkedControl("表格", "开始", label);
    await verifyHistoricalCopy(page, request, "spreadsheet", id, initial.revision + 1, () => expect(cell).toHaveText("新值"));
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
});

async function verifyHistoricalCopy(page: Page, request: APIRequestContext, kind: string, id: string, version: number, checkCopy: () => Promise<void>) {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const read = async (path: string) => (await (await request.get(`${api}/${path}`)).json() as SnapshotEnvelope).artifact;
  const source = await read(`${id}/snapshot`);
  const historical = await read(`${id}/revisions/${version}`);
  expect(historical.payload).not.toEqual(source.payload);
  await page.getByRole("button", { name: ["whiteboard", "mindmap"].includes(kind) ? "文件菜单" : "文件", exact: true }).click();
  await page.getByRole("menuitem", { name: "历史版本", exact: true }).click();
  const panel = page.getByRole("dialog", { name: "历史版本" });
  await panel.getByRole("button", { name: new RegExp(`^版本 ${version} `) }).click();
  const article = panel.getByRole("article", { name: `版本 ${version} 预览` });
  await expect(article).toBeVisible();
  const checkPreview = async () => {
    if (kind === "spreadsheet") await expect(article.getByRole("cell", { name: "新值" })).toBeVisible();
    if (kind === "presentation") await expect(article).toContainText("第 1 / 1 张");
    if (kind === "mindmap") {
      await expect(article.getByRole("img")).toBeVisible();
      await expect.poll(() => article.locator("img").evaluate((img: HTMLImageElement) => img.naturalWidth)).toBeGreaterThan(0);
    }
    if (kind === "whiteboard") {
      await expect(article).toContainText("1 个画布对象");
      await expect(article.locator("[data-element-id]")).toHaveCount(1);
    }
  };
  await checkPreview();
  await panel.getByRole("button", { name: "放大预览" }).click();
  await expect(page.getByRole("dialog", { name: `放大预览版本 ${version}` })).toBeVisible();
  await checkPreview();
  await page.getByRole("button", { name: "关闭预览" }).click();
  await checkPreview();
  checkedControl(editors[kind], "文件菜单", "历史版本");
  checkedControl(editors[kind], "历史版本 · 预览", "放大预览");
  const copying = page.waitForResponse(r => r.url().endsWith(`/revisions/${version}/copy`));
  await panel.getByRole("button", { name: "生成副本" }).click();
  const response = await copying;
  expect(response.status()).toBe(201);
  const meta = await response.json();
  expect(meta.id).not.toBe(id);
  try {
    await expect(page).toHaveURL(new RegExp(meta.id));
    await checkCopy();
    expect(await read(`${meta.id}/snapshot`)).toEqual({ ...historical, artifactId: meta.id, revision: 1 });
    expect(await read(`${id}/snapshot`)).toEqual(source);
    await page.reload();
    await checkCopy();
    await expect(page.getByRole("button", { name: "撤销", exact: true })).toBeDisabled();
    if (kind !== "spreadsheet") {
      await page.getByRole("button", { name: kind === "presentation" ? "文件" : "文件菜单", exact: true }).click();
      const currentCopy = page.waitForResponse(r => r.url().endsWith(`/artifacts/${meta.id}/revisions/1/copy`));
      await page.getByRole("menuitem", { name: "生成副本", exact: true }).click();
      const current = await (await currentCopy).json();
      expect(current.id).toBeTruthy();
      expect([id, meta.id]).not.toContain(current.id);
      try {
        await expect(page).toHaveURL(new RegExp(current.id));
        await checkCopy();
        expect(await read(`${current.id}/snapshot`)).toEqual({ ...historical, artifactId: current.id, revision: 1 });
        checkedControl(editors[kind], "文件菜单", "生成副本");
      } finally {
        await deleteFixture(request, { artifactId: current.id, revision: 1 });
      }
    }
  } finally {
    await deleteFixture(request, { artifactId: meta.id, revision: 1 });
  }
}

test("presentation history pages through the old speaker notes without changing the deck", async ({ page, request }) => {
  const api = "http://127.0.0.1:8788/api/artifacts";
  const created = await request.post(api, { data: { kind: "presentation", title: "E2E 备注预览" } });
  const { id, version } = await created.json();
  const commit = async (baseRevision: number, payloads: Array<{ type: string; [key: string]: unknown }>) => {
    const transactionId = crypto.randomUUID();
    const response = await request.post(`${api}/${id}/transactions`, {
      headers: { "if-match": `"${baseRevision}"`, "x-transaction-id": transactionId },
      data: {
        protocolVersion: 1, artifactId: id, baseRevision, actorId: "dev-user", origin: "local",
        transactionId, intentId: crypto.randomUUID(),
        commands: payloads.map(payload => ({ typeId: `presentation.${payload.type}`, commandId: crypto.randomUUID(), payload })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
  };
  try {
    await commit(version, [
      { type: "createSlide", index: 0, slide: { id: "s1", orderKey: "a", name: "封面" } },
      { type: "setSlideNotes", slideId: "s1", notes: "开场介绍" },
      { type: "createSlide", index: 1, slide: { id: "s2", orderKey: "b", name: "小结" } },
      { type: "setSlideNotes", slideId: "s2", notes: "旧版总结" },
    ]);
    await commit(version + 1, [{ type: "setSlideNotes", slideId: "s2", notes: "最新总结" }]);
    await page.goto(`/?doc=${id}`);
    await page.getByRole("button", { name: "文件", exact: true }).click();
    await page.getByRole("menuitem", { name: "历史版本", exact: true }).click();
    const history = page.getByRole("dialog", { name: "历史版本" });
    await history.getByRole("button", { name: new RegExp(`^版本 ${version + 1} `) }).click();
    const preview = history.getByRole("article");
    await expect(preview).toContainText("开场介绍");
    await expect(preview.getByRole("button", { name: "上一张" })).toBeDisabled();
    await preview.getByRole("button", { name: "下一张" }).click();
    await expect(preview).toContainText("旧版总结");
    await history.getByRole("button", { name: "放大预览" }).click();
    await expect(preview).toContainText("旧版总结");
    await expect(preview.getByRole("button", { name: "下一张" })).toBeDisabled();
    await preview.getByRole("button", { name: "上一张" }).click();
    await expect(preview).toContainText("开场介绍");
    const { artifact } = await (await request.get(`${api}/${id}/snapshot`)).json();
    expect(artifact.revision).toBe(version + 2);
    expect(artifact.payload.data.slides[1].notes).toBe("最新总结");
  } finally {
    await deleteFixture(request, { artifactId: id, revision: version });
  }
});
