import { actorHeaders, actorSession, fixtureMember, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { test, expect, type Page } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const readers = {
  document: ".document-reader", spreadsheet: "[aria-label=只读表格]", whiteboard: "[aria-label=只读白板]",
  mindmap: ".space-map img", presentation: ".presentation-playback__viewport",
};
const editors = [
  ["document", "文档", "docx"], ["spreadsheet", "表格", "xlsx"], ["whiteboard", "白板", "svg"],
  ["presentation", "幻灯片", "pptx"], ["mindmap", "思维导图", "svg"],
] as const;
const security = (page: Page) => page.getByRole("dialog", { name: "安全设置" });
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });

for (const [kind, editor, format] of editors) test(editor + "安全设置、查看者复制限制、水印与权限更新", async ({ page, request, browser }, info) => {
  test.setTimeout(90000);
  const guest = await fixtureMember("reader-" + randomUUID().slice(0, 8));
  const headers = actorHeaders(guest);
  const canDiscuss = kind !== "presentation" && kind !== "mindmap";
  const { id } = await (await request.post(root, { data: { kind, title: "春季提案 · " + editor } })).json();
  const url = root + "/" + id;
  const peer = await browser.newPage(actorSession(headers));
  const read = async () => (await request.get(url + "/security")).json();
  const mark = (...labels: string[]) => labels.forEach(label => checkedControl(editor, "安全设置", label));
  try {
    if (kind === "document" || kind === "presentation") {
      const transactionId = randomUUID();
      const payload = kind === "document"
        ? { type: "replaceBlockText", blockId: "block-1", content: { text: "初稿😀\n请核对春季计划", runs: [] } }
        : { type: "createSlide", index: 0, slide: { id: "slide", orderKey: "a", name: "封面" } };
      expect((await request.post(url + "/transactions", {
        headers: { "x-transaction-id": transactionId, "If-Match": '"1"' },
        data: { protocolVersion: 1, transactionId, intentId: randomUUID(), artifactId: id, actorId: "dev-user", baseRevision: 1, origin: "local",
          commands: [{ commandId: randomUUID(), typeId: kind + "." + payload.type, payload }] },
      })).ok()).toBeTruthy();
    }
    const before = await (await request.get(url + "/snapshot")).json();
    expect((await request.put(url + "/collaborators/" + guest, { data: { role: "viewer" } })).status()).toBe(204);
    await page.goto("/?doc=" + id);
    if (kind === "spreadsheet") await page.getByRole("tab", { name: "协作", exact: true }).click();
    await button(page, "分享").click();
    const dialog = security(page);
    const launch = button(page, "安全设置");
    await launch.click();
    const restrict = dialog.getByLabel("禁止复制和下载");
    const forbid = dialog.getByLabel("禁止发表评论和回复");
    const watermark = dialog.getByLabel("开启文件水印");
    await expect(restrict).not.toBeChecked();
    await expect(forbid).toHaveCount(1);
    await expect(forbid).toBeChecked();
    await restrict.check();
    await button(page, "取消").click();
    await expect(dialog).toBeHidden();
    expect(await read()).toMatchObject({ version: 0, allowCopy: true, allowComments: false, watermark: false });
    checkedControl(editor, "分享与授权", "安全设置");
    mark("取消");
    await launch.click();
    await restrict.check();
    await forbid.uncheck();
    await watermark.check();
    await dialog.getByLabel("自定义文字").fill("内部评审");
    await dialog.getByLabel("水印颜色").selectOption("blue");
    await dialog.getByLabel("水印角度").selectOption("0");
    await dialog.getByLabel("水印字号").press("End");
    await dialog.getByLabel("水印不透明度").press("End");
    const style = { fontSize: "26px", opacity: "0.35", color: "rgb(40, 101, 176)", transform: "matrix(1, 0, 0, 1, 0, 0)" };
    for (const [name, value] of Object.entries(style)) {
      await expect(dialog.locator(".file-security__sample span")).toHaveCSS(name === "fontSize" ? "font-size" : name, value);
    }
    if (kind === "document") {
      await page.screenshot({ path: info.outputPath("security.png") });
      await page.setViewportSize({ width: 320, height: 640 });
      expect(await dialog.evaluate(el => el.scrollWidth <= el.clientWidth + 1)).toBe(true);
      await page.screenshot({ path: info.outputPath("security-mobile.png") });
    }
    await button(page, "保存安全设置").click();
    await expect(dialog).toBeHidden();
    const saved = await read();
    expect(saved).toEqual({ version: 1, allowCopy: false, allowComments: true, watermark: true,
      caption: "内部评审", color: "blue", angle: 0, fontSize: 26, opacity: 35 });
    await peer.goto("/?doc=" + id + "&shared=1");
    await expect(peer.locator(readers[kind])).toBeVisible();
    if (kind === "mindmap") await expect.poll(() => peer.locator(readers.mindmap).evaluate(el => (el as HTMLImageElement).naturalWidth)).toBeGreaterThan(0);
    const tile = peer.locator(".space-watermark span").first();
    await expect(tile).toHaveText("内部评审 · " + guest);
    for (const [name, value] of Object.entries(style)) {
      await expect(tile).toHaveCSS(name === "fontSize" ? "font-size" : name, value);
    }
    const download = button(peer, kind === "document" ? "下载 DOCX" : "下载 Excel");
    await expect(peer.locator("a[download]:visible")).toHaveCount(0);
    if (kind === "document" || kind === "spreadsheet") await expect(download).toHaveCount(0);
    for (const event of ["copy", "cut", "dragstart", "contextmenu"]) {
      expect(await peer.evaluate(type => document.body.dispatchEvent(new Event(type, { bubbles: true, cancelable: true })), event)).toBe(false);
    }
    await peer.keyboard.press("Control+c");
    await expect(peer.locator(".viewer-copy-notice")).toBeVisible();
    await peer.emulateMedia({ media: "print" });
    await expect(peer.locator("body")).toBeHidden();
    await peer.emulateMedia({ media: "screen" });
    for (const path of ["/source", "/export/" + format, "/security"]) {
      expect((await request.get(url + path, { headers })).status()).toBe(403);
    }
    mark("禁止复制和下载", "开启文件水印", "自定义文字", "水印颜色", "水印角度", "水印字号", "水印不透明度", "保存安全设置");
    mark("禁止发表评论和回复");
    if (canDiscuss) {
      if (kind === "document") {
        const file = await request.post(url + "/assets", { multipart: {
          file: { name: "合同.txt", mimeType: "text/plain", buffer: Buffer.from("附件正文") },
        } });
        expect(file.status()).toBe(201);
        const attachment = url + "/assets/" + (await file.json()).assetId;
        expect((await request.get(attachment, { headers })).status()).toBe(403);
        expect(await (await request.get(attachment)).text()).toBe("附件正文");
        const article = peer.getByRole("article", { name: "文档正文" });
        await expect(article).toContainText("请核对");
        await article.locator("[data-review-block]").first().evaluate(el => {
          const start = el.querySelector("[data-run-start]")!.firstChild!;
          const end = el.querySelector("[data-run-start]")!.lastChild!;
          const range = document.createRange();
          range.setStart(start, 2); range.setEnd(end, 3);
          const selection = window.getSelection()!;
          selection.removeAllRanges(); selection.addRange(range);
        });
        await button(peer, "评论").click();
      } else if (kind === "spreadsheet") {
        await peer.locator('[data-cell="2:1"]').click();
        await button(peer, "添加批注").click();
      } else {
        await button(peer, "添加评论").click();
        await peer.locator(".wb-canvas").click({ position: { x: 192, y: 180 } });
      }
      const word = kind === "spreadsheet" ? "批注" : "评论";
      const panel = peer.getByRole("complementary", { name: editor + word });
      await panel.getByLabel(word + "内容").fill("已核对，请确认");
      await button(peer, "发送" + word).click();
      await expect(panel.locator("p").filter({ hasText: "已核对，请确认" }).first()).toBeVisible();
      const reply = panel.getByLabel(kind === "document" ? "评论内容" : "回复内容");
      await reply.fill("第二条留言");
      const received = peer.waitForResponse(r => r.url().endsWith("/messages") && r.request().method() === "POST");
      await button(peer, "发送回复").click();
      expect((await received).status()).toBe(201);
      await expect(panel.locator("p").filter({ hasText: "第二条留言" }).first()).toBeVisible();
      await expect(button(peer, "解决" + word)).toHaveCount(0);
      const thread = (await (await request.get(url + "/reviews", { headers })).json()).threads[0];
      expect(thread.messages).toHaveLength(2);
      if (kind === "document") {
        expect(thread.anchor.ranges).toEqual([{ blockId: "block-1", start: 2, end: 7 }]);
        expect(thread.quotedText).toBe("😀\n请核对");
        await peer.screenshot({ path: info.outputPath("reader-comments.png") });
      } else if (kind === "spreadsheet") {
        expect(thread.anchor).toMatchObject({ sheetId: "sheet-1", row: 2, column: 1 });
      } else {
        expect(thread.anchor.x).toBeCloseTo(192, 0);
      }
      expect((await request.patch(url + "/reviews/" + thread.threadId, { headers,
        data: { state: "resolved", expectedStateVersion: thread.stateVersion } })).status()).toBe(403);

    }
    expect((await request.put(url + "/security", { data: {
      ...saved, watermark: false, allowCopy: true, allowComments: false,
    } })).status()).toBe(200);
    await peer.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(tile).toHaveCount(0);
    if (canDiscuss) await expect(button(peer, "发送回复")).toHaveCount(0);
    expect(await peer.evaluate(() => document.body.dispatchEvent(new Event("copy", { bubbles: true, cancelable: true })))).toBe(true);
    if (kind === "document" || kind === "spreadsheet") {
      const received = peer.waitForEvent("download");
      await (process.env.SHEET_TEST_KEY ? download : peer.locator("a[download]").first()).click();
      const file = await received;
      expect(file.suggestedFilename()).toMatch(new RegExp("[.]" + format + "$"));
      expect(await file.failure()).toBeNull();
    }
    expect(await (await request.get(url + "/snapshot")).json()).toEqual(before);
  } finally {
    await request.delete(url);
    await peer.close();
  }
});

test("安全设置并发修改后要求重新读取，旧窗口不能覆盖新设置", async ({ page, request }) => {
  const { id } = await (await request.post(root, { data: { kind: "document", title: "安全设置冲突" } })).json();
  const url = root + "/" + id;
  try {
    await page.goto("/?doc=" + id);
    await button(page,"分享").click();
    await button(page,"安全设置").click();
    const dialog = security(page);
    await dialog.getByLabel("禁止复制和下载").check();
    const policy = await (await request.get(url + "/security")).json();
    expect((await request.put(url + "/security", {data: {...policy, caption:"仅供内部", watermark:true}})).ok()).toBeTruthy();
    await button(page, "保存安全设置").click();
    await expect(dialog.getByRole("alert")).toContainText("其他窗口");
    await button(page, "重新读取").click();
    await expect(dialog.getByLabel("自定义文字")).toHaveValue("仅供内部");
    await expect(dialog.getByLabel("禁止复制和下载")).not.toBeChecked();
    await dialog.getByLabel("禁止复制和下载").check();
    await button(page, "保存安全设置").click();
    await expect(dialog).toBeHidden();
    expect(await (await request.get(url + "/security")).json()).toMatchObject({ version: 2, caption:"仅供内部", allowCopy:false });
  } finally { await request.delete(url); }
});


test("空间水印与文件设置叠加，保留账号，查看者搜索不返回受限正文", async ({ page, request }) => {
  test.setTimeout(60000);
  const owner = "team-" + randomUUID().slice(0, 8);
  const guest = await fixtureMember("member-" + randomUUID().slice(0, 8));
  const headers = actorHeaders(owner), reader = actorHeaders(guest);
  const teams = root + "/spaces";
  const space = (await (await request.post(teams, { headers, data: { name: "协作安全" } })).json()).id;
  const change = async (action: object) => {
    const version = (await (await request.get(teams, { headers })).json()).spaces[0].version;
    expect((await request.patch(teams + "/" + space, {headers, data: { version, action }})).status()).toBe(204);
  };
  const {id} = await (await request.post(root, { headers, data: { kind:"document", title:"评审文稿", spaceId:space } })).json();
  const url = root + "/" + id;
  try {
    await change({ op:"setMember", userId:guest, role:"viewer" });
    await change({ op:"setWatermark", enabled:true });
    const secret = "内部信息" + randomUUID().slice(0, 8);
    const transactionId = randomUUID();
    expect((await request.post(url + "/transactions", {
      headers: { ...headers, "x-transaction-id": transactionId, "If-Match": '"1"' },
      data: { protocolVersion:1, transactionId, intentId:randomUUID(), artifactId:id, actorId:owner, baseRevision:1, origin:"local",
        commands:[{commandId:randomUUID(), typeId:"document.replaceBlockText",
          payload:{type:"replaceBlockText", blockId:"block-1", content:{text:secret, runs:[]}}}] },
    })).ok()).toBeTruthy();
    const search = async () => (await (await request.get(root + "?scope=search&access=shared&q=" + encodeURIComponent(secret), {headers: reader})).json()).matches;
    expect(await search()).toHaveLength(1);
    const edit = async (allowCopy:boolean, watermark:boolean) => {
      const config = await (await request.get(url + "/security", {headers})).json();
      expect((await request.put(url + "/security", {headers, data:{...config, watermark, allowCopy, caption:"项目组"}})).ok()).toBeTruthy();
    };
    await edit(false,true);
    expect(await search()).toEqual([]);
    await signInAs(page, reader);
    await page.goto("/?doc=" + id);
    const tile = page.locator(".space-watermark span").first();
    await expect(tile).toHaveText("项目组 · " + guest);
    await expect(page.getByRole("article")).toContainText(secret);
    const focus = () => page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await edit(true,false);
    await focus();
    await expect(tile).toHaveText(guest);
    expect(await search()).toHaveLength(1);
    await page.emulateMedia({media:"print"});
    await expect(tile).toBeVisible();
    await page.emulateMedia({media:"screen"});
    await change({ op:"setWatermark", enabled:false });
    await focus();
    await expect(tile).toHaveCount(0);
    await edit(false,true);
    expect((await request.put(url + "/collaborators/" + guest, { headers, data:{role:"editor"} })).status()).toBe(204);
    await focus();
    await expect(tile).toHaveText("项目组 · " + guest);
    await expect(page.locator(".block-row__content").first()).toBeVisible();
    expect((await request.get(url + "/export/txt", {headers:reader})).status()).toBe(200);
    expect(await search()).toHaveLength(1);
  } finally {
    await request.delete(url, {headers});
    await change({op:"dissolve"});
  }
});

test("已缓存的普通文档在权限接口单独失败时不能绕过核对，联网重试成功", async ({page,request}) => {
  const {id} = await (await request.post(root,{data:{kind:"document",title:"权限复核"}})).json();
  const pattern = "**/artifacts/" + id + "/access";
  try {
    await page.goto("/?doc=" + id);
    const paragraph = page.locator(".block-row__content").first();
    await expect(paragraph).toBeVisible();
    await page.route(pattern,route => route.abort());
    await page.reload();
    await expect(button(page,"重新核对")).toBeVisible();
    await expect(paragraph).toHaveCount(0);
    await page.unroute(pattern);
    await button(page,"重新核对").click();
    await expect(paragraph).toBeVisible();
  } finally {await request.delete(root+"/"+id);}
});
