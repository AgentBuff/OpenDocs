import { expect, test as base } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "../support/fixtures.js";
import { blockMenu } from "../support/selectors.js";
import { mediaPng } from "../support/mediaFixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const mark = (label: string) => checkedControl("文档", "插入块菜单", label);
const test = base.extend<{ doc: Awaited<ReturnType<typeof open>> }>({
  doc: async ({ page, request }, use) => {
    const fixture = await createDocumentFixture(request, "E2E 块菜单");
    try { await use(await open(page, request, fixture.artifactId)); }
    finally { await deleteFixture(request, fixture); }
  },
});

async function open(page: import("@playwright/test").Page, request: import("@playwright/test").APIRequestContext, id: string) {
  await openDocument(page,id);
  const read = async () => {
    const response = await request.get("http://127.0.0.1:8788/api/artifacts/" + id + "/snapshot");
    expect(response.ok()).toBeTruthy();
    const { artifact } = await response.json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw new Error("文档类型不匹配");
    const model = artifact.payload.data;
    return { revision: artifact.revision, blocks: model.root.map(cid => model.blocks.find(b => b.id === cid)!) };
  };
  const menu = blockMenu(page);
  const show = async (index = 0) => {
    const handle = page.locator(".block-row__handle").nth(index);
    await handle.hover();
    await handle.click();
    await expect(menu).toBeVisible();
  };
  const choose = async (name: string, index = 0) => {
    await show(index);
    await menu.getByRole("menuitem", { name, exact: true }).click();
  };
  const radio = async (name: string) => {
    await show();
    await menu.getByRole("menuitemradio", { name, exact: true }).click();
    await expect(menu).toBeHidden();
  };
  const seed = async () => {
    await page.locator('[contenteditable="true"]').first().click();
    await page.keyboard.insertText("保留原文");
    await waitForPersistedText(request,id,"保留原文");
  };
  return { show, choose, radio, menu, read, seed };
}

test("块菜单在正文与九级标题之间往返，逐项对齐和切换列表", async ({ page, doc }) => {
  await doc.seed();
  const { blocks: [before] } = await doc.read();
  for (const level of [1,2,3,4,5,6,7,8,9,0]) {
    const name = level ? "标题 " + level : "正文";
    await doc.radio(name);
    await expect.poll(async () => (await doc.read()).blocks[0]).toMatchObject({
      id: before.id, kind: level ? { type:"heading", level } : { type:"paragraph" }, content: { text:"保留原文" },
    });
    mark(name);
  }
  // The four-button block menu must not label a distributed paragraph as justified.
  await page.locator(".block-row__content").first().click();
  await page.keyboard.press("Alt+Shift+KeyD");
  await expect.poll(async () => (await doc.read()).blocks[0].presentation).toMatchObject({ align: "justify", wordBreak: true });
  await doc.show();
  const justify = doc.menu.getByRole("menuitemradio", { name: "两端对齐", exact: true });
  await expect(justify).toHaveAttribute("aria-checked", "false");
  await justify.click();
  await expect.poll(async () => (await doc.read()).blocks[0].presentation).toMatchObject({ align: "justify", wordBreak: false });
  await expect(page.locator(".block-row__content").first()).toHaveCSS("text-align-last", "auto");
  for (const [name, align] of [["居中对齐","center"],["右对齐","right"],["两端对齐","justify"],["左对齐","left"]]) {
    await doc.radio(name);
    await expect.poll(async () => (await doc.read()).blocks[0].presentation.align).toBe(align);
    mark(name);
  }
  for (const [name, kind] of [["项目符号","bullet"],["编号列表","ordered"]]) {
    await doc.radio(name);
    await expect.poll(async () => (await doc.read()).blocks[0].presentation.list?.kind).toBe(kind);
    await doc.radio(name);
    await expect.poll(async () => (await doc.read()).blocks[0].presentation.list).toBeNull();
    mark(name);
  }
  const final = await doc.read();
  await page.reload();
  await expect(page.locator('[contenteditable="true"]').first()).toHaveText("保留原文");
  expect(await doc.read()).toEqual(final);
});

test("首尾移动禁用，副本可双向移动和独立删除", async ({ page, doc }) => {
  await doc.seed();
  const { blocks: [first] } = await doc.read();
  await doc.show();
  for (const name of ["上移块","下移块"]) {
    const action = doc.menu.getByRole("menuitem", { name });
    await expect(action).toBeDisabled();
    await action.evaluate(el => (el as HTMLButtonElement).click());
    await expect(doc.menu).toBeVisible();
    expect((await doc.read()).blocks).toEqual([first]);
    checkedGuard("文档","插入块菜单",name);
  }
  await doc.menu.getByRole("menuitem", { name: "创建副本" }).click();
  await expect.poll(async () => (await doc.read()).blocks.length).toBe(2);
  const copy = (await doc.read()).blocks[1];
  expect(copy.id).not.toBe(first.id);
  expect(copy.content).toEqual(first.content);
  mark("创建副本");
  await doc.choose("上移块",1);
  await expect.poll(async () => (await doc.read()).blocks).toEqual([copy,first]);
  mark("上移块");
  await doc.choose("下移块");
  await expect.poll(async () => (await doc.read()).blocks).toEqual([first,copy]);
  mark("下移块");
  await doc.choose("删除块",1);
  await expect.poll(async () => (await doc.read()).blocks).toEqual([first]);
  await page.reload();
  await expect(page.locator(".block-row__handle")).toHaveCount(1);
  mark("删除块");
});

for (const [label, kind] of [
  ["在下方插入块","paragraph"],["分隔线","divider"],["引用块","quote"],["高亮内容块","callout"],["待办事项","todo"],
  ["代码块","code"],["公式 (LaTeX)","oo.formula"],["文档目录","oo.toc"],["倒计时","oo.countdown"],
  ["插入表格","table"],["图片","image"],["附件","attachment"],["链接块","link"],["分页符","pageBreak"],
]) {
  test("块菜单插入并撤销 · " + label, async ({ page, doc }) => {
    const before = await doc.read();
    const file = kind === "image" || kind === "attachment" ? page.waitForEvent("filechooser") : null;
    await doc.choose(label);
    if (file) await (await file).setFiles(kind === "image" ? {name:"说明.png",mimeType:"image/png",buffer:mediaPng} :
      {name:"附录.txt",mimeType:"text/plain",buffer:Buffer.from("appendix")});
    if (kind === "table") await page.getByRole("gridcell", {name:"2行2列表格"}).click();
    if (kind === "link") {
      const dialog = page.getByRole("dialog");
      await dialog.getByLabel("链接地址").fill("https://example.org/block");
      await dialog.getByRole("button", {name:"确定"}).click();
    }
    await expect.poll(async () => (await doc.read()).revision).toBe(before.revision + 1);
    const { blocks } = await doc.read();
    const added = blocks.find(block => block.id !== before.blocks[0].id)!;
    if (kind === "pageBreak") expect(added.presentation.pageBreakBefore).toBe(true);
    else if (kind.startsWith("oo.")) expect(added).toMatchObject({kind:{type:"extension",typeId:kind},data:{type:"extension",data:{typeId:kind}}});
    else if (kind === "image") expect(blocks.some(b => b.data.type === "image" && b.data.data.assetId)).toBe(true);
    else if (kind === "attachment") expect(added.data).toMatchObject({type:kind,data:{fileName:"附录.txt"}});
    else if (kind === "link") expect(blocks).toMatchObject([{ id:before.blocks[0].id, data:{type:kind,data:{url:"https://example.org/block"}} }]);
    else if (kind === "table") {
      await expect(page.getByRole("table", { name: "表格块" }).locator("td")).toHaveCount(4);
      expect(added.data.type).toBe("table");
    } else expect(added.kind.type).toBe(kind);
    await page.getByRole("button",{name:"撤销",exact:true}).click();
    await expect.poll(doc.read).toEqual({...before, revision: before.revision+2});
    mark(label);
  });
}
