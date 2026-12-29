import { unzipSync, strFromU8 } from "fflate";
import { expect, test, type Page } from "@playwright/test";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
  readArtifactRevision,
  waitForPersistedText,
} from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const area = "审阅 · 限制编辑";
const endpoint = "http://127.0.0.1:8788/api/artifacts/";
const secret = "示例保护-4827";
const body = (page: Page) => page.locator(".block-row__content").first();
const dialog = (page: Page) => page.getByRole("dialog", { name: "限制编辑" });
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const mark = (label: string) => checkedControl("文档", area, label);

async function settings(page: Page, protectedNow = false) {
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await button(page, protectedNow ? "查看保护" : "限制编辑").click();
  await expect(dialog(page)).toBeVisible();
  return dialog(page);
}
async function activate(page: Page) {
  await dialog(page).getByLabel("保护密码").fill(secret);
  await dialog(page).getByLabel("确认密码").fill(secret);
  await button(page, "启动保护").click();
  await expect(dialog(page)).toBeHidden();
  await expect(body(page)).toHaveAttribute("contenteditable", "false");
}

test("所有者启用整篇只读，协作者同步受限，接受修订也不能绕过保护", async ({ page, request, browser }) => {
  const file = await createDocumentFixture(request);
  const id = file.artifactId;
  const url = endpoint + id;
  const writer = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": "writer" } });
  try {
    await openDocument(page, id);
    await body(page).fill("alpha");
    await waitForPersistedText(request, id, "alpha");
    const revision = await readArtifactRevision(request, id);
    const before = await (await request.get(url + "/snapshot")).json();
    const suggestion = await request.post(url + "/suggestions", {
      data: {
        threadId: "suggest",
        messageId: "message",
        anchor: { version: 2, revision, ranges: [{ blockId: before.artifact.payload.data.root[0], start: 0, end: 5 }] },
        body: "修改",
        suggestion: { originalText: "alpha", replacement: "beta" },
      },
    });
    expect(suggestion.status()).toBe(201);
    const [thread] = (await suggestion.json()).threads;
    const accept = () =>
      request.patch(url + "/reviews/suggest", { data: { state: "accepted", expectedStateVersion: thread.stateVersion } });
    expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBe(true);
    await writer.goto("/?doc=" + id + "&shared=1");
    await expect(body(writer)).toBeEditable();
    const panel = await settings(page);
    await expect(panel.getByLabel("仅填写格式文本控件")).toBeDisabled();
    checkedGuard("文档", area, "仅填写格式文本控件");
    await button(page, "取消").click();
    await expect(panel).toBeHidden();
    await expect(body(page)).toBeEditable();
    mark("取消");
    await settings(page);
    await expect(panel.getByLabel("整篇只读")).toBeChecked();
    await panel.getByLabel("保护密码").fill(secret);
    await panel.getByLabel("确认密码").fill("different");
    await button(page, "启动保护").click();
    await expect(panel.getByRole("alert")).toHaveText("两次输入的密码不一致");
    await expect(body(writer)).toBeEditable();
    await writer.getByRole("tab", { name: "审阅", exact: true }).click();
    await button(writer, "修订模式").click();
    const decisions = writer.getByRole("complementary", { name: "文档审阅" });
    const acceptOnCard = decisions.getByRole("button", { name: "接受", exact: true });
    await expect(acceptOnCard).toBeEnabled();
    await expect(body(writer).locator("[data-review-added]")).toHaveAttribute("data-review-added", "beta");
    await activate(page);
    await expect(acceptOnCard).toBeDisabled();
    await expect(body(writer).locator("[data-inline-review]")).toHaveCount(0);
    await expect(body(writer)).toHaveAttribute("contenteditable", "false");
    await decisions.getByRole("button", { name: "关闭", exact: true }).click();
    await body(writer).click();
    await writer.keyboard.type("no");
    await expect(body(writer)).toHaveText("alpha");
    await expect(writer.locator(".statusbar__stat-trigger")).toHaveText("1 个字");
    await button(writer, "查找").click();
    const find = writer.getByRole("region", { name: "查找和替换" });
    await find.getByRole("searchbox").fill("alpha");
    await expect(find.locator("output")).toHaveText("1/1");
    await find.getByRole("button", { name: "展开替换" }).click();
    await expect(find.getByLabel("替换内容", { exact: true })).toBeDisabled();
    await expect(find.getByRole("button", { name: "全部替换" })).toBeDisabled();
    await find.getByRole("button", { name: "关闭查找" }).click();
    const notice = await settings(writer, true);
    await expect(notice).toContainText("只有文档所有者");
    await expect(notice.locator("input")).toHaveCount(0);
    await button(writer, "关闭").click();
    const blocked = await accept();
    expect(blocked.status()).toBe(403);
    expect((await blocked.json()).code).toBe("document_protected");
    expect(await (await request.get(url + "/document-protection")).json()).toEqual({ version: 1, mode: "readOnly" });
    expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
    expect(await page.evaluate(() => JSON.stringify([localStorage, sessionStorage]))).not.toContain(secret);
    for (const label of ["整篇只读", "保护密码", "确认密码", "启动保护"]) mark(label);
    await page.reload();
    await expect(button(page, "整篇只读")).toBeVisible();
    await button(page, "整篇只读").click();
    await expect(panel).toContainText("已启用整篇只读");
    await button(page, "取消").click();
    await expect(panel).toBeHidden();
    await expect(body(page)).not.toBeEditable();
    checkedControl("文档", "审阅 · 解除保护", "取消");
    await settings(page, true);
    await panel.getByLabel("保护密码").fill("incorrect");
    await button(page, "解除保护").click();
    await expect(panel.getByRole("alert")).toContainText("密码不正确");
    await expect(body(page)).not.toBeEditable();
    await panel.getByLabel("保护密码").fill(secret);
    await button(page, "解除保护").click();
    await expect(body(page)).toBeEditable();
    await expect(body(writer)).toBeEditable();
    expect(await readArtifactRevision(request, id)).toBe(revision);
    checkedControl("文档", "审阅 · 解除保护", "保护密码");
    checkedControl("文档", "审阅 · 解除保护", "解除保护");
    expect((await accept()).status()).toBe(204);
    await waitForPersistedText(request, id, "beta");
  } finally {
    await writer.close();
    await deleteFixture(request, file);
  }
});

test("仅填写控件允许协作者逐字填写，保留正文、日期、状态和控件结构", async ({ page, request, browser }) => {
  const file = await createDocumentFixture(request);
  const id = file.artifactId;
  const url = endpoint + id;
  const writer = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": "writer" } });
  try {
    await openDocument(page, id);
    await body(page).fill("项目说明");
    for (const name of ["下拉列表控件", "日期选择器控件", "格式文本控件"]) {
      await body(page).click();
      await page.getByRole("tab", { name: "插入", exact: true }).click();
      await button(page, "文档控件").click();
      await page.getByRole("menuitem", { name, exact: true }).click();
    }
    const panel = await settings(page);
    await panel.getByLabel("仅填写格式文本控件").check();
    await activate(page);
    expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBe(true);
    await writer.goto("/?doc=" + id + "&shared=1");
    const prompt = (view: Page) => view.getByRole("textbox", { name: "待填写项" });
    for (const view of [writer, page]) {
      await expect(button(view, "仅填写控件")).toBeVisible();
      await expect(body(view)).not.toBeEditable();
      await expect(button(view, "已完成")).toBeDisabled();
      await expect(view.locator('input[type="date"].block-doc-control__input')).toBeDisabled();
      await expect(button(view, "删除文档控件")).toHaveCount(3);
      await expect(button(view, "删除文档控件").first()).toBeDisabled();
      await expect(prompt(view)).toBeEditable();
    }
    const snapshot = async () => (await (await request.get(url + "/snapshot")).json()).artifact.payload.data;
    const expected = await snapshot();
    expected.blocks.find(
      (block: { data?: { data?: { raw?: { controlKind?: string } } } }) => block.data?.data?.raw?.controlKind === "prompt",
    ).data.data.raw.value = "完成 ABC";
    await prompt(writer).fill("完成 ");
    await prompt(writer).pressSequentially("ABC");
    await expect(prompt(writer)).toHaveValue("完成 ABC");
    await expect.poll(snapshot).toEqual(expected);
    await expect(prompt(page)).toHaveValue("完成 ABC", { timeout: 10000 });
    await writer.reload();
    await expect(prompt(writer)).toHaveValue("完成 ABC");
    await expect(body(writer)).toHaveText("项目说明");
    // Use a supplementary character before the Latin run to exercise UTF-16 selection offsets.
    await prompt(writer).fill("完成🙂 ABC");
    await expect(prompt(page)).toHaveValue("完成🙂 ABC");
    const selectText = async (side: "Home" | "End", count: number) => {
      // Use character motion. Home and End can scroll the document on macOS.
      for (let i=0;i<8;i++) await prompt(writer).press(side === "Home" ? "ArrowLeft" : "ArrowRight");
      for (let i=0;i<count;i++) await prompt(writer).press(side === "Home" ? "Shift+ArrowRight" : "Shift+ArrowLeft");
      expect(await prompt(writer).evaluate(node => {
        const field = node as HTMLInputElement;
        return field.value.slice(field.selectionStart ?? 0,field.selectionEnd ?? 0);
      })).toBe(side === "Home" ? "完成" : "ABC");
      await expect(writer.getByText("已选文字",{exact:true})).toBeVisible();
    };
    await button(writer,"设置控件文字格式").click();
    await selectText("Home",2);
    const tools = writer.getByRole("group",{name:"控件文字格式",exact:true});
    await tools.getByLabel("控件字体").selectOption("宋体");
    await tools.getByRole("button",{name:"加粗"}).click();
    await selectText("End",3);
    await tools.getByLabel("控件字体").selectOption("Arial");
    await tools.getByLabel("控件字号").selectOption("20");
    const preview = (view:Page) => view.locator(".prompt-field__preview");
    for (const view of [writer,page]) {
      await expect(preview(view)).toHaveText("完成🙂 ABC");
      await expect(preview(view).getByText("完成",{exact:true})).toHaveCSS("font-weight","700");
      await expect(preview(view).getByText("ABC",{exact:true})).toHaveCSS("font-family","Arial");
      await expect(preview(view).getByText("ABC",{exact:true})).toHaveCSS("font-size","20px");
    }
    await writer.reload();
    await expect(preview(writer)).toHaveText("完成🙂 ABC");
    const saved = await snapshot();
    const control = saved.blocks.find((block:{id:string}) => block.id === expected.blocks.find(
      (b:{data?:{data?:{raw?:{controlKind?:string}}}}) => b.data?.data?.raw?.controlKind === "prompt").id);
    expect(control.data.data.raw.promptRunsV1).toMatchObject([
      {start:0,end:2,style:{fontFamily:"宋体",bold:true}},
      {start:2,end:4,style:{}},
      {start:4,end:7,style:{fontFamily:"Arial",fontSize:20}},
    ]);
    const exported = await request.get(url + "/export/docx");
    expect(exported.ok()).toBe(true);
    const xml = strFromU8(unzipSync(await exported.body())["word/document.xml"]);
    const parts = xml.match(/<w:r>.*?<\/w:r>/gs) ?? [];
    const chinese = parts.find(item => item.includes(">完成<"));
    expect(chinese).toContain("宋体");
    expect(chinese).toContain("<w:b");
    expect(parts.find(item => item.includes(">ABC<"))).toContain("Arial");
    mark("仅填写格式文本控件");
  } finally {
    await writer.close();
    await deleteFixture(request, file);
  }
});

test("保护在保存途中生效，服务端拒绝写入，解除后可重试原草稿", async ({ page, request }) => {
  const file = await createDocumentFixture(request);
  const id = file.artifactId;
  const url = endpoint + id;
  const apply = async (mode: "readOnly" | "off", expectedVersion: number) => {
    const res = await request.put(url + "/document-protection", {
      data: { mode, expectedVersion, expectedRevision: file.revision, password: secret },
    });
    expect(res.status()).toBe(200);
  };
  try {
    await openDocument(page, id);
    const draft = "保留的编辑草稿";
    const rejected = page.waitForResponse((res) => res.url().endsWith("/transactions") && res.status() === 403);
    await page.route(
      "**/transactions",
      async (route) => {
        await apply("readOnly", 0);
        await route.continue();
      },
      { times: 1 },
    );
    await body(page).fill(draft);
    await button(page, "保存").click();
    expect((await (await rejected).json()).code).toBe("document_protected");
    await expect(body(page)).toHaveAttribute("contenteditable", "false");
    await expect(body(page)).toHaveText(draft);
    expect(await readArtifactRevision(request, id)).toBe(file.revision);
    await apply("off", 1);
    await expect(body(page)).toBeEditable();
    await button(page, "保存").click();
    await waitForPersistedText(request, id, draft);
    expect(await readArtifactRevision(request, id)).toBe(file.revision + 1);
  } finally {
    await deleteFixture(request, file);
  }
});

test("保护状态离线沿用，重新联网后同步解除，窄屏可取消", async ({ page, request }) => {
  const file = await createDocumentFixture(request);
  const id = file.artifactId;
  try {
    await openDocument(page, id);
    const panel = await settings(page);
    await page.setViewportSize({ width: 360, height: 580 });
    await expect(panel).toBeVisible();
    expect(await panel.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
    await button(page, "取消").click();
    await page.setViewportSize({ width: 1440, height: 900 });
    await settings(page);
    await activate(page);
    await page.route("**/document-protection", (route) => route.abort());
    await page.reload();
    await expect(button(page, "整篇只读")).toBeVisible();
    await expect(body(page)).toHaveAttribute("contenteditable", "false");
    await button(page, "整篇只读").click();
    await expect(panel.getByRole("alert")).toContainText("暂时无法确认");
    await expect(panel.locator("input")).toHaveCount(0);
    await page.keyboard.press("Escape");
    await expect(panel).toBeHidden();
    const res = await request.put(endpoint + id + "/document-protection", {
      data: { mode: "off", expectedVersion: 1, expectedRevision: file.revision, password: secret },
    });
    expect(res.status()).toBe(200);
    await page.unroute("**/document-protection");
    await page.evaluate(() => window.dispatchEvent(new Event("online")));
    await expect(body(page)).toBeEditable();
  } finally {
    await deleteFixture(request, file);
  }
});

for (const [mode, label] of [["commentsOnly","仅批注"],["suggestionsOnly","仅修订"]] as const) {
  test(label + "保护保留评论，跨账号限制正文写入与修订决定", async ({page,request,browser}) => {
    test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要独立协作者");
    const file = await createDocumentFixture(request);
    const id = file.artifactId;
    const url = endpoint + id;
    const editor = {"x-oo-user":"review-writer"};
    const viewer = {"x-oo-user":"review-reader"};
    const writer = await browser.newPage({extraHTTPHeaders:editor});
    try {
      await openDocument(page,id);
      await body(page).fill("alpha");
      await waitForPersistedText(request,id,"alpha");
      const before = await (await request.get(url+"/snapshot")).json();
      const {revision}=before.artifact;
      const blockId=before.artifact.payload.data.root[0];
      // Leave the first two letters outside the inline suggestion. Clicking a mark opens its thread.
      const anchor={version:2,revision,ranges:[{blockId,start:2,end:5}]};
      const comment = (key:string) => ({threadId:key,messageId:key+"-msg",anchor,body:"校对",mentions:[]});
      const proposal = (key:string) => ({...comment(key),suggestion:{originalText:"pha",replacement:"beta"}});
      for (const [name,role] of [["review-writer","editor"],["review-reader","viewer"]]) {
        expect((await request.put(url+"/collaborators/"+name,{data:{role}})).status()).toBe(204);
      }
      const original = "before-" + crypto.randomUUID();
      const existing = await request.post(url+"/suggestions",{data:proposal(original)});
      expect(existing.status()).toBe(201);
      const [thread] = (await existing.json()).threads;
      const panel = await settings(page);
      await panel.getByRole("radio",{name:label,exact:true}).check();
      await activate(page);
      expect(await (await request.get(url+"/document-protection")).json()).toEqual({version:1,mode});
      await writer.goto("/?doc="+id+"&shared=1");
      await expect(button(writer,label)).toBeVisible();
      await expect(body(writer)).toHaveAttribute("contenteditable","false");
      const writeId = crypto.randomUUID();
      const denied = await request.post(url+"/transactions",{
        headers:{...editor,"If-Match":'"'+revision+'"',"x-transaction-id":writeId},
        data:{protocolVersion:1,transactionId:writeId,intentId:crypto.randomUUID(),artifactId:id,
          actorId:"review-writer",baseRevision:revision,origin:"local",commands:[{commandId:crypto.randomUUID(),
            typeId:"document.replaceBlockText",payload:{type:"replaceBlockText",blockId,content:{text:"直接修改",runs:[]}}}]}});
      expect(denied.status(),await denied.text()).toBe(403);
      expect((await request.post(url+"/reviews",{headers:editor,data:comment(crypto.randomUUID())})).status()).toBe(201);
      expect((await request.post(url+"/suggestions",{headers:viewer,data:proposal(crypto.randomUUID())})).status()).toBe(403);
      const suggestion = await request.post(url+"/suggestions",{headers:editor,data:proposal(crypto.randomUUID())});
      expect(suggestion.status()).toBe(mode==="commentsOnly"?403:201);
      for (const state of ["accepted","rejected"]) {
        const response = await request.patch(url+"/reviews/"+original,{headers:editor,data:{state,expectedStateVersion:thread.stateVersion}});
        expect(response.status(),await response.text()).toBe(403);
      }
      if (mode === "suggestionsOnly") {
        await body(writer).click({position:{x:2,y:12}});
        await expect(writer.getByRole("textbox",{name:"直接输入修订"})).toBeFocused();
        await writer.keyboard.press("End");
        await writer.keyboard.type(" edit");
        await writer.keyboard.press("Enter");
        await expect.poll(async () => (await (await request.get(url+"/reviews")).json()).threads
          .some((t:{suggestion?:{replacement:string}})=>t.suggestion?.replacement===" edit")).toBe(true);
      } else {
        await body(writer).click();
        await writer.keyboard.type("blocked");
        await expect(writer.getByRole("textbox",{name:"直接输入修订"})).toHaveCount(0);
      }
      expect(await (await request.get(url+"/snapshot")).json()).toEqual(before);
      await settings(page,true);
      await panel.getByLabel("保护密码").fill(secret);
      await button(page,"解除保护").click();
      await expect(body(writer)).toBeEditable();
      expect((await request.patch(url+"/reviews/"+original,{headers:editor,data:{state:"rejected",expectedStateVersion:thread.stateVersion}})).status()).toBe(204);
      mark(label);
    } finally { await writer.close(); await deleteFixture(request,file); }
  });
}

test("只读例外限指定成员和段落，混合写入整批拒绝，降权再加入不恢复旧例外", async ({ page, request, browser }) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需多用户身份");
  const file = await createDocumentFixture(request,"局部编辑");
  const id = file.artifactId, url = endpoint + id;
  const headers = {"x-oo-user":"partial-writer"};
  const peer = await browser.newPage({extraHTTPHeaders:headers});
  const snapshot = async () => (await (await request.get(url+"/snapshot")).json()).artifact;
  const grant = async (role:string) =>
    expect((await request.put(url + "/collaborators/partial-writer",{data:{role}})).status()).toBe(204);
  try {
    await openDocument(page,id);
    await body(page).fill("不可修改");
    await body(page).press("End");
    await page.keyboard.press("Enter");
    await page.keyboard.insertText("请补充");
    await waitForPersistedText(request,id,"请补充");
    await grant("editor");
    await request.put(url+"/collaborators/other-editor",{data:{role:"editor"}});
    const form = await settings(page);
    await form.getByText("开放指定段落").click();
    await form.getByLabel("段落编辑成员").selectOption("partial-writer");
    await form.getByRole("checkbox",{name:/请补充/}).check();
    await activate(page);
    const before = await snapshot();
    const [first,second] = before.payload.data.root;
    const policy = async (who:string) => (await (await request.get(url+"/document-protection",{headers:{"x-oo-user":who}})).json());
    expect((await policy("partial-writer")).editableBlocks).toEqual([second]);
    expect((await policy("other-editor")).editableBlocks).toBeUndefined();
    const write = async (ids:string[])=>{
      const tx=crypto.randomUUID(), revision=(await snapshot()).revision;
      return request.post(url+"/transactions",{headers:{...headers,"If-Match":'"'+revision+'"',"x-transaction-id":tx},
        data:{protocolVersion:1,transactionId:tx,intentId:crypto.randomUUID(),artifactId:id,
          actorId:"partial-writer",baseRevision:revision,origin:"local",commands:ids.map(blockId=>({
            commandId:crypto.randomUUID(),typeId:"document.replaceBlockText",
            payload:{type:"replaceBlockText",blockId,content:{text:"不允许",runs:[]}}}))}});
    };
    expect((await write([second,first])).status()).toBe(403);
    expect(await snapshot()).toEqual(before);
    await peer.goto("/?doc="+id+"&shared=1");
    const allowed = peer.locator(".block-row__content").nth(1);
    await expect(body(peer)).not.toBeEditable();
    await expect(allowed).toBeEditable();
    await allowed.fill("本周五交付");
    await waitForPersistedText(request,id,"本周五交付");
    await peer.reload();
    await expect(allowed).toHaveText("本周五交付");
    await expect(body(peer)).toHaveText("不可修改");
    await grant("viewer");
    await grant("editor");
    expect((await policy("partial-writer")).editableBlocks).toBeUndefined();
    expect((await write([second])).status()).toBe(403);
    await expect(allowed).not.toBeEditable();
  } finally { await peer.close(); await deleteFixture(request,file); }
});
