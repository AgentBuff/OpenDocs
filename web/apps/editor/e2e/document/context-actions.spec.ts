import { mediaPng } from "../support/mediaFixture.js";
import { expect, test, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision, waitForPersistedText, type DocumentFixture } from "../support/fixtures.js";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { blockMenuTrigger } from "../support/selectors.js";

const area = "空段落右键";
const mark = (label: string) => checkedControl("文档", area, label);
const menu = (page: Page) => page.getByRole("menu", { name: "文档右键菜单" });
const item = (page: Page, name: string) => menu(page).getByRole("menuitem", { name, exact: true });

test.describe("Document context menu actions", () => {
  let fixture: DocumentFixture;
  test.beforeEach(async ({ request }) => { fixture = await createDocumentFixture(request, "E2E parity context actions"); });
  test.afterEach(async ({ request }) => { await deleteFixture(request, fixture); });

  test("空段落限制选区命令，窗口缩小时仍能操作末尾的书签", async ({ page, request, context }) => {
    const read = async () => {
      const response = await request.get("http://127.0.0.1:8788/api/artifacts/" + fixture.artifactId + "/snapshot");
      const { artifact } = await response.json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw new Error("文档类型错误");
      return { revision: artifact.revision, model: artifact.payload.data };
    };
    const before = await read();
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click();
    await page.evaluate(() => navigator.clipboard.writeText("未变"));
    await editor.click({ button: "right" });
    for (const [name, suffix] of [["剪切", "⌘X"], ["复制", "⌘C"], ["插入链接", "⌘K"], ["清除格式", ""]]) {
      const command = item(page, name);
      await expect(command).toBeDisabled();
      await command.evaluate(el => (el as HTMLButtonElement).click());
      await expect(menu(page)).toBeVisible();
      await expect(page.getByRole("dialog")).toHaveCount(0);
      expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("未变");
      expect(await read()).toEqual(before);
      checkedGuard("文档", area, name + suffix);
    }
    await page.setViewportSize({ width: 480, height: 300 });
    await expect(menu(page)).toBeInViewport({ ratio: 1 });
    await item(page, "书签").click();
    await page.setViewportSize({ width: 1200, height: 800 });
    const panel = page.getByRole("complementary", { name: "书签与引用" });
    await panel.getByLabel("书签名称", { exact: true }).fill("起始段");
    await panel.getByRole("button", { name: "添加书签", exact: true }).click();
    await expect.poll(async () => (await read()).model.references.bookmarks).toMatchObject([
      { name: "起始段", blockId: before.model.root[0] },
    ]);
    expect((await read()).revision).toBe(before.revision + 1);
    await page.reload();
    await expect(editor).toHaveText("");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(async () => (await read()).model).toEqual(before.model);
    mark("书签");
  });

  test("部分选区复制、剪切、撤销并插入链接，首尾字符和表情完整保留", async ({ page, request, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    const select = async () => {
      await selectOffsets(page, ".block-row__content", 1, 4);
      await rightClickSelection(page);
    };
    await editor.fill("A中🙂Z");
    await waitForPersistedText(request, fixture.artifactId, "A中🙂Z");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const revision = () => readArtifactRevision(request, fixture.artifactId);
    const before = await revision();
    await select();
    await item(page, "复制").click();
    await expect(menu(page)).toBeHidden();
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("中🙂");
    expect(await revision()).toBe(before);
    mark("复制⌘C");
    await page.evaluate(() => navigator.clipboard.writeText("剪切前"));
    await select();
    await item(page, "剪切").click();
    await expect(editor).toHaveText("AZ");
    await expect.poll(revision).toBe(before + 1);
    expect(await page.evaluate(() => navigator.clipboard.readText())).toBe("中🙂");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(editor).toHaveText("A中🙂Z");
    await expect.poll(revision).toBe(before + 2);
    mark("剪切⌘X");
    await select();
    await item(page, "插入链接").click();
    const dialog = page.getByRole("dialog", { name: "文字超链接" });
    await dialog.getByLabel("链接地址", { exact: true }).fill("https://example.org/selection");
    await dialog.getByRole("button", { name: "确定", exact: true }).click();
    await expect.poll(revision).toBe(before + 3);
    await page.reload();
    await expect(editor).toHaveText("A中🙂Z");
    await expect(editor.locator("a")).toHaveText("中🙂");
    await expect(editor.locator("a")).toHaveAttribute("href", "https://example.org/selection");
    mark("插入链接⌘K");
  });

  test("context rich paste replaces its captured range, clears formatting and undoes atomically", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click(); await page.keyboard.type("prefix old suffix");
    await selectOffsets(page, ".block-row__content", 7, 10);
    await page.evaluate(() => navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob(["NEW"], { type: "text/plain" }), "text/html": new Blob(["<b>NEW</b>"], { type: "text/html" }),
    })]));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
    await expect(editor).toHaveText("prefix NEW suffix"); await expect(editor.locator("strong")).toHaveText("NEW");
    mark("粘贴⌘V");
    await page.keyboard.press("ControlOrMeta+z"); await expect(editor).toHaveText("prefix old suffix");
    await expect(page.getByRole("button", { name: "重做", exact: true })).toBeEnabled();
    await page.keyboard.press("ControlOrMeta+Shift+z"); await expect(editor.locator("strong")).toHaveText("NEW");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await selectOffsets(page, ".block-row__content", 7, 10);
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "清除格式", exact: true }).click();
    await expect(editor.locator("strong")).toHaveCount(0); await expect(editor).toHaveText("prefix NEW suffix");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload(); await expect(editor).toHaveText("prefix NEW suffix"); await expect(editor.locator("strong")).toHaveCount(0);
    mark("清除格式");
  });

  test("context plain paste ignores HTML marks and denied reads preserve the source", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click(); await page.keyboard.type("keep");
    await selectOffsets(page, ".block-row__content", 0, 4);
    await page.evaluate(() => navigator.clipboard.write([new ClipboardItem({
      "text/plain": new Blob(["plain"], { type: "text/plain" }), "text/html": new Blob(["<b>plain</b>"], { type: "text/html" }),
    })]));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "仅文本粘贴", exact: true }).click();
    await expect(editor).toHaveText("plain"); await expect(editor.locator("strong")).toHaveCount(0);
    mark("仅文本粘贴⌘⇧V");
    await selectOffsets(page, ".block-row__content", 0, 5);
    await page.evaluate(() => Object.defineProperty(navigator, "clipboard", { configurable: true, value: { read: async () => { throw new Error("denied"); } } }));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
    await expect(page.getByRole("alert")).toBeVisible(); await expect(editor).toHaveText("plain");
  });

  test("link blocks expose the saved target and permit validated editing without replacing their text", async ({ page }) => {
    await openDocument(page, fixture.artifactId);
    const editor = page.locator(".block-row__content").first();
    await editor.click(); await page.keyboard.type("reference");
    await blockMenuTrigger(page, "打开块菜单").click();
    await page.getByRole("menuitem", { name: "链接块", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "插入链接块" });
    await dialog.getByRole("textbox", { name: "显示标题" }).fill("参考资料");
    await dialog.getByRole("textbox", { name: "链接地址" }).fill("https://example.com/first");
    await dialog.getByRole("button", { name: "确定" }).click();
    const link = page.locator(".block-link-controls a");
    await expect(link).toHaveAttribute("href", "https://example.com/first");
    await expect(link).toHaveAttribute("target", "_blank");
    await page.getByRole("button", { name: "编辑链接", exact: true }).click();
    await page.getByRole("textbox", { name: "链接地址", exact: true }).fill("javascript:alert(1)");
    await page.getByRole("button", { name: "保存链接", exact: true }).click();
    await expect(page.getByRole("alert")).toContainText("完整");
    await page.getByRole("textbox", { name: "链接地址", exact: true }).fill("https://example.com/updated");
    await page.getByRole("button", { name: "保存链接", exact: true }).click();
    await expect(link).toHaveAttribute("href", "https://example.com/updated");
    await expect(editor).toHaveText("reference"); await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect(link).toHaveAttribute("href", "https://example.com/updated");
    await expect(editor).toHaveText("reference");
    await expect(page.locator(".block-row__content").nth(1)).toHaveText("参考资料");
  });

  test("反向跨段右键粘贴保留图文表顺序，全文图片替换支持续写和撤销", async ({ page, request }) => {
    await openDocument(page, fixture.artifactId);
    const rows = page.locator(".block-row__content");
    const saved = () => expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const read = async () => {
      const {artifact} = await (await request.get("http://127.0.0.1:8788/api/artifacts/" + fixture.artifactId + "/snapshot")).json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw Error();
      const model = artifact.payload.data;
      return model.root.map(id => model.blocks.find(b => b.id === id)!);
    };
    await rows.first().click();
    await page.keyboard.type("abc");
    await page.keyboard.press("Enter");
    await page.keyboard.type("def");
    await expect(rows).toHaveText(["abc","def"]);
    await saved();
    const prior = await read();
    await rows.evaluateAll((els, data) => {
      const node = (el: Element) => document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
      window.getSelection()!.setBaseAndExtent(node(els[1]), 2, node(els[0]), 1);
      document.dispatchEvent(new Event("selectionchange"));
      const html = '<p><b>开头</b></p><img src="data:image/png;base64,' + data + '"><table><tr><td>单元格</td></tr></table><p>结尾</p>';
      Object.defineProperty(navigator, "clipboard", { configurable: true, value: {
        read: async () => [new ClipboardItem({ "text/html": new Blob([html], { type:"text/html" }) })],
      } });
      els[0].dispatchEvent(new MouseEvent("contextmenu", { bubbles:true, cancelable:true, clientX: 240, clientY: 260 }));
    }, mediaPng.toString("base64"));
    await item(page, "粘贴").click();
    await expect(page.locator(".block-table__cell").first()).toHaveText("单元格");
    await saved();
    const pasted = await read();
    expect(pasted.map(b => b.content?.text ?? b.kind.type)).toEqual(["a","开头","image","table","结尾","f"]);
    expect(pasted[1].content?.runs[0].style.bold).toBe(true);
    await page.keyboard.press("ControlOrMeta+z");
    await expect(rows).toHaveText(["abc","def"]);
    await saved();
    expect(await read()).toEqual(prior);
    await rows.first().press("ControlOrMeta+a");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-document-selected", "true");
    await rows.first().evaluate((el, bytes) => {
      const clipboardData = new DataTransfer();
      clipboardData.items.add(new File([Uint8Array.from(bytes)], "粘贴.png", {type:"image/png"}));
      el.dispatchEvent(new ClipboardEvent("paste", {bubbles:true, cancelable:true, clipboardData}));
    }, Array.from(mediaPng));
    await expect(rows).toHaveText([""]);
    await saved();
    expect((await read()).map(b => b.kind.type)).toEqual(["image","paragraph"]);
    await expect(rows.first()).toBeFocused();
    await page.keyboard.type("续写");
    await saved();
    await page.reload();
    await expect(rows).toHaveText(["续写"]);
    expect((await read()).map(b => b.kind.type)).toEqual(["image","paragraph"]);
  });

  test("table context paste replaces only selected characters and supports grid alignment", async ({ page, context }) => {
    await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    await openDocument(page, fixture.artifactId);
    await blockMenuTrigger(page, "插入块").click(); await page.getByLabel("插入表格").click();
    await page.getByRole("gridcell", { name: "2行2列表格" }).click();
    const cell = page.locator(".block-table__cell").first();
    await cell.click(); await page.keyboard.type("abcde");
    await selectOffsets(page, ".block-table__cell", 1, 4);
    await page.evaluate(() => navigator.clipboard.writeText("NEW"));
    await rightClickSelection(page); await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
    await expect(cell).toHaveText("aNEWe");
    await cell.evaluate(node => (node as HTMLElement).blur());
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect(cell).toHaveText("aNEWe");
    await cell.click();
    await page.getByRole("button", { name: "选择第 1 行", exact: true }).click({ button: "right" });
    await page.getByRole("menuitem", { name: "单元格对齐方式", exact: true }).hover();
    await page.getByRole("menuitem", { name: "居中对齐", exact: true }).click();
    await expect(cell).toHaveCSS("text-align", "center");
    await expect(page.locator(".block-table__cell").nth(1)).toHaveCSS("text-align", "center");
    await expect(page.locator(".block-table__cell").nth(2)).not.toHaveCSS("text-align", "center");
  });
});

async function selectOffsets(page: Page, selector: string, start: number, end: number) {
  await page.locator(selector).first().evaluate((element, offsets) => {
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    let node: Node | null; let position = 0;
    const range = document.createRange();
    let setStart = false;
    while ((node = walker.nextNode())) {
      const length = node.textContent?.length ?? 0;
      if (!setStart && offsets.start <= position + length) { range.setStart(node, offsets.start - position); setStart = true; }
      if (offsets.end <= position + length) { range.setEnd(node, offsets.end - position); break; }
      position += length;
    }
    const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(range);
  }, { start, end });
}

async function rightClickSelection(page: Page) {
  const point = await page.evaluate(() => {
    const range = window.getSelection()?.getRangeAt(0);
    if (!range) throw new Error("Expected a text selection");
    const rect = range.getBoundingClientRect();
    return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
  });
  await page.mouse.click(point.x, point.y, { button: "right" });
}

test("带图片的 Word 表格右键粘贴可取消，图片在原单元格内重开、编辑、撤销及 DOCX 往返", async ({page,request}, info) => {
  const file = await createDocumentFixture(request);
  try {
    await openDocument(page,file.artifactId);
    const row = page.locator(".block-row__content").first();
    await row.fill("原文");
    await waitForPersistedText(request,file.artifactId,"原文");
    const revision = () => readArtifactRevision(request,file.artifactId);
    const before = await revision();
    const paste = async (accept:boolean) => {
      await row.click();
      await row.evaluate((el, data) => {
        const n = document.createTreeWalker(el,NodeFilter.SHOW_TEXT).nextNode()!;
        window.getSelection()!.setBaseAndExtent(n,2,n,0);
        document.dispatchEvent(new Event("selectionchange"));
        const img = (alt:string) => '<img src="data:image/png;base64,'+data+'" width="60" height="30" alt="'+alt+'">';
        const html = '<table class="MsoTableGrid"><tr><td><p><b>甲🙂</b>'+img("首图")+'中'+img("次图")+'尾</p></td><td>乙</td></tr></table><p>尾段</p>';
        Object.defineProperty(navigator,"clipboard",{configurable:true,value:{
          read:async()=>[new ClipboardItem({"text/html":new Blob([html],{type:"text/html"})})],
        }});
        el.dispatchEvent(new MouseEvent("contextmenu",{bubbles:true,cancelable:true,clientX:260,clientY:260}));
      },mediaPng.toString("base64"));
      const dialog = page.waitForEvent("dialog");
      const click = item(page,"粘贴").click();
      const prompt = await dialog;
      const message = prompt.message();
      await (accept ? prompt.accept() : prompt.dismiss());
      await click;
      expect(message).toContain("2 张图片");
    };
    await paste(false);
    await expect(row).toHaveText("原文");
    expect(await revision()).toBe(before);
    await paste(true);
    const verify = async () => {
      const cells = page.locator(".block-table__cell");
      await expect(cells).toHaveText(["甲🙂中尾","乙"]);
      const images = cells.first().locator("img");
      await expect(images).toHaveCount(2);
      await expect(images.first()).toHaveAttribute("alt","首图");
      await expect(images.last()).toHaveAttribute("alt","次图");
      await expect.poll(() => images.evaluateAll(nodes => nodes.map(img => (img as HTMLImageElement).naturalWidth))).toEqual([120,120]);
      await expect(images.first()).toHaveCSS("width","60px");
      await expect(page.locator(".block-image")).toHaveCount(0);
      await expect(page.getByText("尾段",{exact:true}).first()).toBeVisible();
    };
    await verify();
    await expect.poll(revision).toBe(before+1);
    await page.reload();
    await verify();
    const root = "http://127.0.0.1:8788/api/artifacts/";
    const exported = await request.get(root + file.artifactId + "/export/docx");
    expect(exported.ok()).toBeTruthy();
    const buffer = await exported.body();
    const mimeType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    await info.attach("inline-cell.docx", {body:buffer, contentType:mimeType});
    const res = await request.post(root+"import", {multipart:{file:{name:"inline-cell.docx",mimeType,buffer}}});
    expect(res.ok(),await res.text()).toBeTruthy();
    const {id} = await res.json();
    try {
      await openDocument(page,id);
      await verify();
      // A forged inline reference must not bind a different document's
      // upload or turn a local attachment into an image. Neither writes a revision.
      const endpoint = root + file.artifactId;
      const readSnapshot = async (url:string) => ((await (await request.get(url+"/snapshot")).json()) as SnapshotEnvelope).artifact;
      const table = async (url:string) => {
        const {payload} = await readSnapshot(url);
        if (payload.kind !== "document") throw Error();
        const block = payload.data.blocks.find(block=>block.data.type==="table");
        if (block?.data.type !== "table") throw Error();
        const first = block.data.data.rows[0];
        return {blockId:block.id,rowId:first.id,cell:first.cells[0]};
      };
      const {blockId,rowId,cell:original} = await table(endpoint);
      const foreign = (await table(root+id)).cell.images![0].assetId;
      const upload = await request.post(endpoint+"/assets",{multipart:{
        file:{name:"notes.txt",mimeType:"text/plain",buffer:Buffer.from("private")},
      }});
      expect(upload.ok()).toBeTruthy();
      const attachment = (await upload.json()).assetId;
      for (const assetId of [foreign,attachment]) {
        const transactionId = crypto.randomUUID();
        const payload = { type:"replaceTableCellText", blockId, rowId, cellId:original.id,
          content:original.content, images:original.images!.map(image=>({...image,assetId})) };
        const response = await request.post(endpoint+"/transactions",{
          headers:{"if-match":'"'+(before+1)+'"',"x-transaction-id":transactionId},
          data:{protocolVersion:1,artifactId:file.artifactId,baseRevision:before+1,transactionId,intentId:transactionId,
            actorId:"cell-picture-check",origin:"local",commands:[{commandId:crypto.randomUUID(),typeId:"document.replaceTableCellText",payload}]},
        });
        expect(response.status(),await response.text()).toBe(400);
        expect(await revision()).toBe(before+1);
        expect((await table(endpoint)).cell).toEqual(original);
      }
      expect((await request.delete(endpoint+"/assets/"+attachment)).ok()).toBeTruthy();
    } finally { await deleteFixture(request,{artifactId:id,revision:1}); }
    await openDocument(page,file.artifactId);
    await verify();
    const cell = page.locator(".block-table__cell").first();
    await cell.focus();
    await cell.locator("img").first().evaluate((img,data) => {
      const range = document.createRange();
      range.setStartAfter(img);
      range.collapse(true);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      const clipboardData = new DataTransfer();
      clipboardData.setData("text/html", '<b>图</b><img alt="插图" src="data:image/png;base64,'+data+'">');
      img.closest("td")!.dispatchEvent(new ClipboardEvent("paste",{clipboardData,bubbles:true,cancelable:true}));
    },mediaPng.toString("base64"));
    await expect(cell.locator("img")).toHaveCount(3);
    await expect.poll(revision).toBe(before+2);
    await page.keyboard.type("x");
    const inlineText = () => cell.evaluate(el => {
      const clone = el.cloneNode(true) as HTMLElement;
      clone.querySelectorAll("img").forEach(img => img.replaceWith("["+img.alt+"]"));
      return clone.textContent;
    });
    await expect.poll(inlineText).toBe("甲🙂[首图]图[插图]x中[次图]尾");
    await expect.poll(revision).toBe(before+3);
    await page.reload();
    await expect.poll(inlineText).toBe("甲🙂[首图]图[插图]x中[次图]尾");
    for (let i=0;i<2;i++) {
      await page.getByRole("button",{name:"撤销",exact:true}).click();
      await expect.poll(revision).toBe(before+4+i);
    }
    await verify();
    await cell.focus();
    await cell.locator("img").first().evaluate(img => {
      const range = document.createRange();
      range.selectNode(img);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
    });
    await page.keyboard.press("Backspace");
    await expect(cell.locator("img")).toHaveCount(1);
    await expect(cell.locator("img")).toHaveAttribute("alt","次图");
    await expect.poll(revision).toBe(before+6);
    await page.reload();
    await expect(cell.locator("img")).toHaveAttribute("alt","次图");
    await page.getByRole("button",{name:"撤销",exact:true}).click();
    await verify();
    await page.getByRole("button",{name:"撤销",exact:true}).click();
    await expect(row).toHaveText("原文");
    await expect(page.locator(".block-image")).toHaveCount(0);
    await expect(page.locator(".block-table")).toHaveCount(0);
  } finally {await deleteFixture(request,file);}
});
