import { defaultCodeBlockConfig } from "@open-office/schema/artifact";
import { expect, test as base, type Page } from "@playwright/test";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { seed, snapshot } from "../support/documentCommands.js";

const text = ["头春🙂夏", "风景在路上", "秋冬尾", "引用以外"];
const rows = (page: Page) => page.locator(".block-row__content");
const test = base.extend<{ read: ReturnType<typeof snapshot>["read"] }>({
  read: async ({ page, request }, use) => {
    const file = await createDocumentFixture(request, "跨段拖选");
    try {
      const { read } = snapshot(request, file.artifactId);
      const block = (await read()).model.blocks[0];
      await seed(request, file.artifactId, [
        { type: "replaceBlockText", blockId: block.id, content: { text: text[0], runs: [] } },
        ...text.slice(1).map((value, index) => ({
          type: "insertBlock" as const, index: index + 1,
          block: { ...block, id: "row-" + index, content: { text: value, runs: [] } },
        })),
      ]);
      await openDocument(page, file.artifactId);
      await expect(rows(page)).toHaveText(text);
      await use(read);
    } finally { await deleteFixture(request, file); }
  },
});

async function point(page: Page, index: number, offset: number) {
  return rows(page).nth(index).evaluate((el, offset) => {
    const node = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
    const range = document.createRange();
    range.setStart(node, offset);
    range.collapse(true);
    const rect = range.getBoundingClientRect();
    return { x: rect.left + 1, y: rect.top + rect.height / 2 };
  }, offset);
}

// Use actual pointer events. A programmatic Range alone misses Chromium's
// clipping to one editing host and its right-click selection reset.
async function drag(page: Page, reverse = false, gap = false) {
  const left = await point(page, 0, 1);
  const right = await point(page, 2, 2);
  const [a,b] = reverse ? [right,left] : [left,right];
  await page.mouse.move(a.x, a.y);
  await page.mouse.down();
  await page.mouse.move(b.x, b.y + (gap ? 13 : 0), { steps: 12 });
  const selected = () => page.evaluate(() => {
    const nodes = [...document.querySelectorAll(".block-row__content")];
    const selection = window.getSelection()!;
    const index = (node: Node | null) => nodes.findIndex(el => el.contains(node));
    return [index(selection.anchorNode), index(selection.focusNode),
      selection.anchorOffset, selection.focusOffset, CSS.highlights.has("oo-paragraph-selection")];
  });
  const expected = reverse ? [2,0,2,1,true] : [0,2,1,2,true];
  await expect.poll(selected).toEqual(expected);
  await page.mouse.up();
  await expect.poll(selected).toEqual(expected);
}

test("正文每段约 30px，跨三段实时选中，右键复制和批注保留完整选区", async ({ page, context, read }) => {
  const before = await read();
  await context.grantPermissions(["clipboard-read","clipboard-write"]);
  await page.getByRole("button", { name: "审阅", exact: true }).click();
  const panel = page.getByRole("complementary", { name: "文档审阅" });
  await expect(panel).toBeVisible();
  const ys = await rows(page).evaluateAll(nodes => nodes.map(el => el.getBoundingClientRect().top));
  for (const [i, y] of ys.slice(1).entries()) expect(Math.abs(y - ys[i] - 30)).toBeLessThan(1);
  await drag(page);
  await expect(panel).toContainText("已选择3段");
  const middle = await point(page, 1, 2);
  await page.mouse.click(middle.x, middle.y, {button:"right"});
  await page.getByRole("menuitem", {name:"复制", exact:true}).click();
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe("春🙂夏\n风景在路上\n秋冬");
  await expect(panel).toContainText("春🙂夏 风景在路上 秋冬");
  expect(await read()).toEqual(before);
});

test("反向跨段拖选支持复制、加粗和一步撤销，键盘不会只修改首段", async ({page, context, read}) => {
  const before = await read();
  await context.grantPermissions(["clipboard-read","clipboard-write"]);
  await drag(page, true);
  await page.keyboard.press("ControlOrMeta+c");
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe("春🙂夏\n风景在路上\n秋冬");
  await page.keyboard.press("ControlOrMeta+b");
  await expect.poll(async () => (await read()).model.blocks.map(b => b.content?.runs.filter(r => r.style.bold).map(r => [r.start,r.end]))).toEqual([
    [[1,4]], [[0,5]], [[0,2]], [],
  ]);
  await page.getByRole("button", { name:"撤销", exact:true }).click();
  await expect.poll(async () => (await read()).model).toEqual(before.model);
});

test("松开在段间空白仍精确到末段字符，删除与重开后撤销保留段外内容", async ({page, read}) => {
  const before = await read();
  await drag(page, false, true);
  await page.keyboard.press("Backspace");
  await expect(rows(page)).toHaveText(["头尾", "引用以外"]);
  await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
  await page.reload();
  await expect(rows(page)).toHaveText(["头尾", "引用以外"]);
  await page.getByRole("button", { name:"撤销", exact:true }).click();
  await expect.poll(async () => (await read()).model).toEqual(before.model);
});

for (const kind of ["代码块", "表格", "空段"] as const) {
  for (const reverse of [false, true]) {
    base(`${reverse ? "向上" : "向下"}拖选跨过${kind}，复制完整内容，删除后一次撤销`, async ({ page, context, request }) => {
      const file = await createDocumentFixture(request, "混排拖选");
      try {
        await context.grantPermissions(["clipboard-read", "clipboard-write"]);
        const { read } = snapshot(request, file.artifactId);
        const first = (await read()).model.blocks[0];
        const middle = { ...first, id: "middle", content: { text: "", runs: [] } };
        const block: typeof first = kind === "代码块" ? {
          ...middle, kind: { type: "code" }, content: { text: "echo 111", runs: [] },
          data: { type: "code", data: defaultCodeBlockConfig() },
        } : kind === "表格" ? {
          ...middle, kind: { type: "table" }, content: null,
          data: { type: "table", data: {
            columns: [{ id: "column", width: null }],
            rows: [{ id: "row", height: null, cells: [{ id: "cell", content: { text: "单元格", runs: [] } }] }],
            mergedRanges: [],
          } },
        } : middle;
        await seed(request, file.artifactId, [
          { type: "replaceBlockText", blockId: first.id, content: { text: "头春夏", runs: [] } },
          { type: "insertBlock", index: 1, block },
          { type: "insertBlock", index: 2, block: { ...first, id: "last", content: { text: "秋冬尾", runs: [] } } },
        ]);
        const before = await read();
        await openDocument(page, file.artifactId);
        await expect(rows(page).last()).toHaveText("秋冬尾");
        if (kind !== "空段") {
          const index = reverse ? (await rows(page).count()) - 1 : 0;
          const edge = await point(page, index, reverse ? 0 : 3);
          await page.mouse.click(edge.x, edge.y);
          await page.keyboard.press(reverse ? "Shift+ArrowLeft" : "Shift+ArrowRight");
          expect(await rows(page).nth(index).evaluate(el => el.contains(window.getSelection()?.focusNode ?? null))).toBe(true);
          expect(await read()).toEqual(before);
        }
        const start = await point(page, 0, 1);
        const end = await point(page, await rows(page).count() - 1, 2);
        const [a, b] = reverse ? [end, start] : [start, end];
        await page.mouse.move(a.x, a.y);
        await page.mouse.down();
        await page.mouse.move(b.x, b.y, { steps: 18 });
        await page.mouse.up();
        await expect.poll(() => page.evaluate(() => CSS.highlights.has("oo-paragraph-selection"))).toBe(true);
        await page.keyboard.press("ControlOrMeta+c");
        const value = kind === "代码块" ? "echo 111" : kind === "表格" ? "单元格" : "";
        await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(`春夏\n${value}\n秋冬`);
        expect(await read()).toEqual(before);
        await page.keyboard.press("Backspace");
        await expect(rows(page)).toHaveText(["头尾"]);
        await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
        await page.getByRole("button", { name: "撤销", exact: true }).click();
        await expect.poll(async () => (await read()).model).toEqual(before.model);
      } finally { await deleteFixture(request, file); }
    });
  }
}


test("Shift 左右键跨段保持原锚点，表情逐字扩选、收缩和反向替换", async ({page,context,read}) => {
  await context.grantPermissions(["clipboard-read","clipboard-write"]);
  const key = (direction: "Left"|"Right") => page.keyboard.press("Shift+Arrow"+direction);
  const endpoints = () => rows(page).evaluateAll(nodes => {
    const s = window.getSelection()!;
    return [nodes.findIndex(n=>n.contains(s.anchorNode)), s.anchorOffset,
      nodes.findIndex(n=>n.contains(s.focusNode)),s.focusOffset];
  });
  await rows(page).nth(1).click();
  await page.keyboard.press("Home");
  await page.keyboard.press("ArrowRight");
  await key("Left");
  await key("Left");
  await expect.poll(endpoints).toEqual([1,1,0,5]);
  await key("Left");
  await key("Left");
  await expect.poll(endpoints).toEqual([1,1,0,2]);
  await page.keyboard.press("ControlOrMeta+c");
  await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("🙂夏\n风");
  for (let i=0;i<4;i++) await key("Right");
  await expect.poll(endpoints).toEqual([1,1,1,1]);
  for (let i = 0; i < 4; i++) await page.keyboard.press("ArrowRight");
  await expect.poll(endpoints).toEqual([1,5,1,5]);
  await key("Right");
  await key("Right");
  await expect.poll(endpoints).toEqual([1,5,2,1]);
  await key("Left");
  await key("Left");
  await expect.poll(endpoints).toEqual([1,5,1,5]);
  await page.keyboard.press("Home");
  await key("Left");
  await key("Left");
  await page.keyboard.press("Backspace");
  await expect(rows(page)).toHaveText(["头春🙂风景在路上","秋冬尾","引用以外"]);
  await expect.poll(async ()=>(await read()).model.blocks.length).toBe(3);
  await page.keyboard.press("ControlOrMeta+z");
  await expect(rows(page)).toHaveText(text);
});

base("Shift 扩选穿过空段，组合字符与家庭表情保持完整", async ({ page, context,request }) => {
  const file=await createDocumentFixture(request,"键盘跨空段");
  try {
    await context.grantPermissions(["clipboard-read","clipboard-write"]);
    await openDocument(page,file.artifactId);
    await rows(page).first().click();
    await page.keyboard.insertText("甲e\u0301👨‍👩‍👧");
    await page.keyboard.press("Enter");
    await page.keyboard.press("Enter");
    await page.keyboard.insertText("乙");
    await expect(rows(page)).toHaveText(["甲e\u0301👨‍👩‍👧","","乙"]);
    for(let i=0;i<5;i++) await page.keyboard.press("Shift+ArrowLeft");
    await page.keyboard.press("ControlOrMeta+c");
    await expect.poll(()=>page.evaluate(()=>navigator.clipboard.readText())).toBe("e\u0301👨‍👩‍👧\n\n乙");
    await page.keyboard.press("Backspace");
    await expect(rows(page)).toHaveText(["甲"]);
  } finally { await deleteFixture(request,file) }
});
