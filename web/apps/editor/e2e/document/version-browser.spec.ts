import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { verifyRevisionFilters, markRestore } from "../support/revisionFilters.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision, waitForPersistedText } from "../support/fixtures.js";
import { blockMenu, blockMenuTrigger } from "../support/selectors.js";

test("history previews, downloads and copies an older snapshot without overwriting current content", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E 版本");
  const id = fixture.artifactId;
  let copyId: string | undefined;
  try {
    await openDocument(page, id);
    const body = page.locator(".block-row__content").first();
    await body.fill("发布前 😀");
    await waitForPersistedText(request, id, "发布前 😀");
    const version = await readArtifactRevision(request, id);
    await body.fill("已发布");
    await waitForPersistedText(request, id, "已发布");
    const latest = await readArtifactRevision(request, id);
    const history = page.getByRole("complementary", { name: "历史版本" });
    const preview = history.getByRole("article", { name: `版本 ${version} 预览` });
    const selectOld = async () => {
      await page.getByRole("button", { name: "文件菜单" }).click();
      await page.getByRole("menuitem", { name: "历史版本" }).click();
      await history.getByRole("button", { name: new RegExp(`^版本 ${version} `) }).click();
      await expect(preview).toContainText("发布前 😀");
      await expect(body).toHaveText("已发布");
      await expect(page.locator(".statusbar__stat-trigger")).toHaveText("3 个字");
    };
    await selectOld();
    const downloading = page.waitForEvent("download");
    await history.getByRole("button", { name: "下载文本" }).click();
    const file = await downloading;
    expect(file.suggestedFilename()).toContain(`版本${version}.txt`);
    expect(await readFile(await file.path(), "utf8")).toBe("发布前 😀");
    checkedControl("文档", "历史版本 · 预览", "下载文本");
    checkedControl("文档", "顶栏", "文件菜单");
    checkedControl("文档", "文件菜单", "历史版本");
    const wordDownload = page.waitForEvent("download");
    await history.getByRole("button", { name: "下载此版" }).click();
    const word = await wordDownload;
    expect(word.suggestedFilename()).toContain(`版本${version}.docx`);
    const imported = await request.post("http://127.0.0.1:8788/api/artifacts/import", { multipart: {
      file: { name: word.suggestedFilename(), mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await readFile(await word.path()) },
    } });
    expect(imported.ok()).toBeTruthy();
    const importedId = (await imported.json()).id;
    try {
      await waitForPersistedText(request, importedId, "发布前 😀");
    } finally {
      await deleteFixture(request, { artifactId: importedId, revision: 1 });
    }
    await history.getByRole("button", { name: "恢复此版" }).click();
    await history.getByRole("button", { name: "取消" }).click();
    expect(await readArtifactRevision(request, id)).toBe(latest);
    const created = page.waitForResponse(r => r.url().endsWith(`/api/artifacts/${id}/revisions/${version}/copy`) && r.request().method() === "POST");
    await history.getByRole("button", { name: "生成副本" }).click();
    copyId = (await (await created).json() as { id: string }).id;
    await expect(page).toHaveURL(new RegExp(copyId));
    await waitForPersistedText(request, copyId, "发布前 😀");
    expect(await readArtifactRevision(request, id)).toBe(latest);

    await openDocument(page, id);
    await selectOld();
    await history.getByRole("button", { name: "恢复此版" }).click();
    await history.getByRole("button", { name: "确认恢复" }).click();
    await expect(body).toHaveText("发布前 😀");
    await expect(page.locator(".statusbar__stat-trigger")).toHaveText("4 个字");
    await expect(history).toContainText(`版本 ${latest + 1}（当前）`);
    await expect(history.getByRole("listitem").first()).toContainText("从版本 " + version + " 恢复");
    markRestore("文档");
    expect(await readArtifactRevision(request, id)).toBe(latest + 1);
    await page.reload();
    await expect(body).toHaveText("发布前 😀");
  } finally {
    if (copyId && copyId !== id) await deleteFixture(request, { artifactId: copyId, revision: 1 });
    await deleteFixture(request, fixture);
  }
});

test("an old version retains its image after undo and the copy loads its own asset", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E 图片版本");
  const id = fixture.artifactId;
  let copyId: string | undefined;
  try {
    await openDocument(page, id);
    await blockMenuTrigger(page, "插入块").click();
    const menu = blockMenu(page);
    await menu.getByRole("menuitem", { name: "图片", exact: true }).click();
    await menu.getByLabel("在此处上传图片", { exact: true }).setInputFiles({
      name: "version.svg", mimeType: "image/svg+xml",
      buffer: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="72" height="32"><rect width="72" height="32" fill="blue"/></svg>'),
    });
    const image = page.locator(".block-image img");
    await expect(image).toHaveJSProperty("naturalWidth", 72);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const version = await readArtifactRevision(request, id);
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(image).toHaveCount(0);
    await expect.poll(() => readArtifactRevision(request, id)).toBe(version + 1);
    await page.getByRole("button", { name: "文件菜单" }).click();
    await page.getByRole("menuitem", { name: "历史版本" }).click();
    const history = page.getByRole("complementary", { name: "历史版本" });
    await history.getByRole("button", { name: new RegExp(`^版本 ${version} `) }).click();
    await expect(history.locator("article img")).toHaveJSProperty("naturalWidth", 72);
    const created = page.waitForResponse(r => r.url().endsWith(`/api/artifacts/${id}/revisions/${version}/copy`) && r.request().method() === "POST");
    await history.getByRole("button", { name: "生成副本" }).click();
    copyId = (await (await created).json() as { id: string }).id;
    expect(copyId).not.toBe(id);
    await expect(page).toHaveURL(new RegExp(copyId));
    await page.reload();
    await expect(image).toHaveAttribute("src", new RegExp(`/api/artifacts/${copyId}/assets/`));
    await expect(image).toHaveJSProperty("naturalWidth", 72);
    expect(await readArtifactRevision(request, id)).toBe(version + 1);
  } finally {
    if (copyId && copyId !== id) await deleteFixture(request, { artifactId: copyId, revision: 1 });
    await deleteFixture(request, fixture);
  }
});

test("save version flushes edits, detects concurrent names, and removes only the name", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E 命名");
  const id = fixture.artifactId;
  const api = `http://127.0.0.1:8788/api/artifacts/${id}/revisions`;
  try {
    await openDocument(page, id);
    const body = page.locator(".block-row__content").first();
    const menu = page.getByRole("button", { name: "文件菜单" });
    const history = page.getByRole("complementary", { name: "历史版本" });
    const input = history.getByRole("textbox", { name: "版本名称" });
    const click = (name: string) => history.getByRole("button", { name, exact: true }).click();
    await body.fill("送审的内容");
    await menu.click();
    await page.getByRole("menuitem", { name: "保存版本", exact: true }).click();
    await expect(input).toBeVisible();
    await waitForPersistedText(request, id, "送审的内容");
    const revision = await readArtifactRevision(request, id);
    await input.fill("   ");
    await expect(history.getByRole("button", { name: "保存名称" })).toBeDisabled();
    await input.fill("  初审 🎯  ");
    await input.press("Enter");
    await expect(history.locator("small")).toHaveText("初审 🎯");
    expect(await readArtifactRevision(request, id)).toBe(revision);
    await click("关闭");
    await body.fill("新内容");
    await waitForPersistedText(request, id, "新内容");
    const latest = await readArtifactRevision(request, id);
    await page.reload();
    await menu.click();
    await page.getByRole("menuitem", { name: "历史版本" }).click();
    await click("已命名版本");
    await expect(history.getByRole("listitem")).toHaveCount(1);
    const select = (name: string) => history.getByRole("button", { name: new RegExp(name) }).click();
    await select("初审 🎯");
    await expect(history.getByRole("article")).toContainText("送审的内容");
    await click("重命名");
    await input.fill("本地名称");
    expect((await request.put(`${api}/${revision}/label`, { data: { name: "来自另一会话", expectedLabelVersion: 1 } })).status()).toBe(204);
    await click("保存名称");
    await expect(history.getByRole("alert")).toContainText("其他人");
    await click("刷新列表");
    await select("来自另一会话");
    await click("重命名");
    await input.fill("签发稿");
    await click("保存名称");
    await expect(history.locator("small")).toHaveText("签发稿");
    await click("移除名称");
    await click("确认移除");
    await expect(history).toContainText("暂无已命名版本");
    await click("全部版本");
    await select(`^版本 ${revision} `);
    checkedControl("文档", "文件菜单", "保存版本");
    for (const label of ["全部版本", "已命名版本"]) checkedControl("文档", "历史版本 · 筛选", label);
    for (const label of ["版本名称", "保存名称"]) checkedControl("文档", "历史版本 · 命名", label);
    await expect(history.getByRole("article")).toContainText("送审的内容");
    await expect(body).toHaveText("新内容");
    expect(await readArtifactRevision(request, id)).toBe(latest);
  } finally {
    await deleteFixture(request, fixture);
  }
});

test("file copy flushes the current edit and reuses the copy after a lost response", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "E2E 副本重试");
  const id = fixture.artifactId;
  const copies = new Set<string>();
  const keys: string[] = [];
  try {
    await openDocument(page, id);
    await page.route(`**/artifacts/${id}/revisions/*/copy`, async route => {
      keys.push(route.request().headers()["x-transaction-id"]);
      const response = await route.fetch();
      const meta = await response.json();
      if (meta.id && meta.id !== id) copies.add(meta.id);
      if (keys.length === 1) await route.abort("failed");
      else await route.fulfill({ response });
    });
    const copy = async () => {
      await page.getByRole("button", { name: "文件菜单" }).click();
      await page.getByRole("menuitem", { name: "生成副本", exact: true }).click();
    };
    const body = page.locator(".block-row__content").first();
    await body.fill("复制时需要保存的文字");
    await copy();
    await expect.poll(() => copies.size).toBe(1);
    await expect(page).toHaveURL(new RegExp(id));
    await copy();
    const [copyId] = copies;
    await expect(page).toHaveURL(new RegExp(copyId));
    expect(keys[0]).toBeTruthy();
    expect(keys).toEqual([keys[0], keys[0]]);
    expect(copies.size).toBe(1);
    await expect(body).toHaveText("复制时需要保存的文字");
    await waitForPersistedText(request, id, "复制时需要保存的文字");
    await waitForPersistedText(request, copyId, "复制时需要保存的文字");
    expect(await readArtifactRevision(request, copyId)).toBe(1);
    checkedControl("文档", "文件菜单", "生成副本");
  } finally {
    for (const artifactId of copies) await deleteFixture(request, { artifactId, revision: 1 });
    await deleteFixture(request, fixture);
  }
});

test("跨账号修订人来自提交者，命名、撤权和搜索不会改写历史", async ({page, request, browser}) => {
  const file = await createDocumentFixture(request, "多人修订");
  const id = file.artifactId;
  const base = "http://127.0.0.1:8788/api/artifacts/" + id;
  const editor = "writer-102";
  const writer = await browser.newPage(actorSession(actorHeaders(editor)));
  try {
    const grant = await request.put(base + "/collaborators/" + editor, {data:{role:"editor"}});
    expect(grant.status()).toBe(204);
    await writer.goto("/?doc=" + id + "&shared=1");
    const paragraph = writer.locator(".block-row__content").first();
    await expect(paragraph).toBeEditable();
    await paragraph.fill("协作者提交的版本");
    await waitForPersistedText(request, id, "协作者提交的版本");
    const revision = await readArtifactRevision(request, id);
    const label = async (version:number, name:string) => {
      const result=await request.put(base + "/revisions/" + version + "/label",{data:{name,expectedLabelVersion:0}});
      expect(result.status()).toBe(204);
    };
    await label(file.revision, "最初版本");
    await label(revision, "校对完成");
    await writer.getByRole("button", {name:"文件菜单",exact:true}).click();
    await writer.getByRole("menuitem", {name:"历史版本",exact:true}).click();
    const drawer=writer.getByRole("complementary",{name:"历史版本"});
    await expect(drawer.getByRole("listitem").first()).toContainText("修订人 " + editor);
    await drawer.getByRole("button",{name:/最初版本/}).click();
    await expect(drawer.getByRole("article")).toBeVisible();
    await expect(drawer.getByRole("button",{name:"恢复此版"})).toHaveCount(0);
    await writer.close();
    expect((await request.delete(base + "/collaborators/" + editor)).ok()).toBe(true);
    expect((await request.get(base + "/revisions",{ headers:actorHeaders(editor) })).status()).toBe(403);
    await openDocument(page,id);
    await page.getByRole("button",{name:"文件菜单",exact:true}).click();
    await page.getByRole("menuitem",{name:"历史版本",exact:true}).click();
    const panel=page.getByRole("complementary",{name:"历史版本"});
    await expect(panel.getByRole("listitem")).toHaveCount(2);
    await verifyRevisionFilters(panel,"文档",file.revision,"最初版本");
    await panel.getByLabel("修订人").selectOption(editor);
    await panel.getByLabel("版本操作").selectOption("edit");
    await panel.getByRole("button",{name:"已命名版本"}).click();
    const list=panel.getByRole("listitem");
    await expect(list).toHaveCount(1);
    await expect(list).toContainText("校对完成");
    await expect(list).toContainText("修订人 " + editor);
    await panel.getByRole("button",{name:/校对完成/}).click();
    await expect(panel.getByRole("article")).toContainText("协作者提交的版本");
    await panel.getByLabel("修订人").selectOption("dev-user");
    await expect(list).toHaveCount(0);
    await expect(panel.getByRole("article")).toHaveCount(0);
    expect(await readArtifactRevision(request,id)).toBe(revision);
  } finally {
    if (!writer.isClosed()) await writer.close();
    await deleteFixture(request,file);
  }
});
