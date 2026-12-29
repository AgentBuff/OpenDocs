import { blockMenu } from "../support/selectors.js";
import { mediaPng } from "../support/mediaFixture.js";
import { defaultCodeBlockConfig } from "@open-office/schema/artifact";
import { expect, test as base, type Page } from "@playwright/test";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";
import { seed, snapshot } from "../support/documentCommands.js";

const test = base.extend<{
  doc: ReturnType<typeof snapshot> & { id: string; open: () => Promise<void> };
}>({
  doc: async ({ page, request }, use) => {
    const fixture = await createDocumentFixture(request, "块下方继续正文");
    try {
      await use({
        id: fixture.artifactId,
        ...snapshot(request, fixture.artifactId),
        open: async () => {
          await openDocument(page, fixture.artifactId);
        },
      });
    } finally {
      await deleteFixture(request, fixture);
    }
  },
});

const code = (page: Page) => page.getByRole("textbox", { name: "代码内容" });
const rows = (page: Page) => page.locator(".block-row[data-block-id]");
const body = (page: Page) => rows(page).last().locator(".block-row__content");
async function insert(page: Page, label: string) {
  await body(page).click();
  await page.getByRole("tab", { name: "插入", exact: true }).click();
  await page
    .getByRole("tabpanel", { name: "插入" })
    .getByRole("button", { name: label, exact: true })
    .click();
}
async function clickBelow(page: Page) {
  const last = rows(page).last();
  await last.scrollIntoViewIfNeeded();
  const r = (await last.boundingBox())!;
  await page.mouse.click(r.x + 85, r.y + r.height + 25);
}
test("从插入栏新建代码块后可直接键入，普通回车换行，末尾下方向键立即接正文", async ({
  doc,
  page,
}) => {
  await doc.open();
  await insert(page, "代码块");
  await expect(code(page)).toBeFocused();
  await page.keyboard.insertText("const a = 1;");
  await page.keyboard.press("Enter");
  await page.keyboard.insertText("return a;");
  await expect(code(page)).toHaveValue("const a = 1;\nreturn a;");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.insertText("下面继续");
  await expect(body(page)).toHaveText("下面继续");
  await expect(body(page)).toBeFocused();
  await test
    .info()
    .attach("code-after.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
  await expect
    .poll(async () =>
      (await doc.read()).model.blocks.map((b) => [
        b.kind.type,
        b.content?.text,
      ]),
    )
    .toEqual([
      ["paragraph", ""],
      ["code", "const a = 1;\nreturn a;"],
      ["paragraph", "下面继续"],
    ]);
  const { model } = await doc.read();
  expect(model.blocks[2].presentation).toEqual(model.blocks[0].presentation);
  await page.reload();
  await expect(code(page)).toHaveValue("const a = 1;\nreturn a;");
  await expect(body(page)).toHaveText("下面继续");
});
test("末尾代码块下方点击纸张可继续正文，重复点击不增空行", async ({
  doc,
  page,
}) => {
  await doc.open();
  await insert(page, "代码块");
  await code(page).fill("print(1)");
  await clickBelow(page);
  await expect(rows(page)).toHaveCount(3);
  await expect(body(page)).toBeFocused();
  await clickBelow(page);
  await page.keyboard.insertText("测试正文");
  await expect(body(page)).toHaveText("测试正文");
  await expect(rows(page)).toHaveCount(3);
});
test("代码块内的 Ctrl 或 Command 加回车不会把换行写进源代码", async ({
  doc,
  page,
}) => {
  await doc.open();
  await insert(page, "代码块");
  await code(page).fill("let n");
  await code(page).press("ControlOrMeta+Enter");
  await expect(rows(page)).toHaveCount(3);
  await expect(body(page)).toBeFocused();
  await expect(code(page)).toHaveValue("let n");
});

async function gutter(page: Page, label: string) {
  const trigger = page.locator(".block-row__handle").first();
  await trigger.hover();
  await trigger.click();
  await blockMenu(page)
    .getByRole("menuitem", { name: label, exact: true })
    .click();
}
const after = (page: Page) =>
  page.getByRole("button", { name: "在此块下方继续正文", exact: true });
test("已有后段时方向键移动不改版本，下方按钮单独插入可撤销的正文", async ({
  doc,
  page,
  request,
}) => {
  const first = (await doc.read()).model.blocks[0]!;
  await seed(request, doc.id, [
    {
      type: "insertBlock",
      index: 1,
      block: { ...first, id: "next", content: { text: "保留后段", runs: [] } },
    },
  ]);
  await doc.open();
  await gutter(page, "代码块");
  await expect(code(page)).toBeFocused();
  await code(page).fill("A\nB");
  await expect
    .poll(
      async () =>
        (await doc.read()).model.blocks.find((b) => b.kind.type === "code")
          ?.content?.text,
    )
    .toBe("A\nB");
  const before = await doc.read();
  await code(page).evaluate((el: HTMLTextAreaElement) =>
    el.setSelectionRange(0, 0),
  );
  await code(page).press("ArrowDown");
  await expect(code(page)).toBeFocused();
  await code(page).evaluate((el: HTMLTextAreaElement) => {
    if (el.selectionStart !== 2) throw new Error("未移到代码第二行开头");
    el.setSelectionRange(el.value.length, el.value.length);
  });
  await code(page).press("ArrowDown");
  await expect(body(page)).toBeFocused();
  expect(await doc.read()).toEqual(before);
  await code(page).hover();
  await after(page).click();
  const newBody = rows(page).nth(2).locator(".block-row__content");
  await expect(rows(page)).toHaveCount(4);
  await expect(newBody).toBeFocused();
  await expect(body(page)).toHaveText("保留后段");
  await expect
    .poll(async () => (await doc.read()).revision)
    .toBe(before.revision + 1);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(async () => (await doc.read()).model).toEqual(before.model);
  await page.keyboard.press("ControlOrMeta+Shift+z");
  await expect(rows(page)).toHaveCount(4);
  await code(page).press("ControlOrMeta+Enter");
  await expect(newBody).toBeFocused();
  await expect(rows(page)).toHaveCount(4);
});
test("代码区中的输入法、选区、缩进和调整高度均不会误退出", async ({
  doc,
  page,
}) => {
  await doc.open();
  await insert(page, "代码块");
  await code(page).fill("ab");
  await code(page).press("Tab");
  await expect(code(page)).toHaveValue(/^ab\s+$/);
  await code(page).press("Shift+ArrowLeft");
  await code(page).press("ArrowDown");
  await expect(code(page)).toBeFocused();
  await code(page).dispatchEvent("keydown", {
    key: "Enter",
    metaKey: true,
    isComposing: true,
  });
  await code(page).dispatchEvent("keydown", { key: "ArrowDown", keyCode: 229 });
  await expect(code(page)).toBeFocused();
  const resize = page.getByRole("separator", { name: "调整代码块高度" });
  const size = await resize.getAttribute("aria-valuenow");
  await resize.press("ArrowDown");
  await expect(resize).not.toHaveAttribute("aria-valuenow", size!);
  await expect(rows(page)).toHaveCount(2);
});
test("相邻特殊块之间继续输入只增同级段落，正文不并入父块", async ({
  doc,
  page,
  request,
}) => {
  const first = (await doc.read()).model.blocks[0]!;
  await seed(request, doc.id, [
    {
      type: "insertBlock",
      parentId: first.id,
      index: 0,
      block: {
        ...first,
        id: "one",
        kind: { type: "code" },
        data: { type: "code", data: defaultCodeBlockConfig() },
      },
    },
    {
      type: "insertBlock",
      parentId: first.id,
      index: 1,
      block: { ...first, id: "two", kind: { type: "divider" }, content: null },
    },
  ]);
  await doc.open();
  await code(page).press("ControlOrMeta+Enter");
  await page.keyboard.insertText("继续书写");
  await expect
    .poll(
      async () =>
        (await doc.read()).model.blocks.find(
          (b) => b.content?.text === "继续书写",
        )?.kind.type,
    )
    .toBe("paragraph");
  const { model } = await doc.read();
  expect(model.root).toEqual([first.id]);
  expect(model.blocks.find((b) => b.id === first.id)?.children).toEqual([
    "one",
    model.blocks.find((b) => b.content?.text === "继续书写")!.id,
    "two",
  ]);
});
test("只读状态不响应代码退出、纸张点击及块下按钮", async ({ doc, page }) => {
  await doc.open();
  await insert(page, "代码块");
  await code(page).fill("readonly");
  await expect
    .poll(async () => (await doc.read()).model.blocks.at(-1)?.content?.text)
    .toBe("readonly");
  const before = await doc.read();
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await page.getByRole("button", { name: "限制编辑", exact: true }).click();
  await page
    .getByRole("dialog", { name: "限制编辑" })
    .getByRole("button", { name: "仅本窗口只读" })
    .click();
  await expect(code(page)).not.toBeEditable();
  await expect(after(page)).toHaveCount(0);
  await code(page).press("ControlOrMeta+Enter");
  await code(page).press("ArrowDown");
  await clickBelow(page);
  await expect(rows(page)).toHaveCount(2);
  expect(await doc.read()).toEqual(before);
});
for (const key of ["ArrowDown", "ControlOrMeta+Enter"]) {
  test(
    "表格保留格内换行和跨行导航，最后一行退出 " + key,
    async ({ doc, page }) => {
      await doc.open();
      await insert(page, "表格");
      await page
        .getByRole("button", { name: "2 行 3 列", exact: true })
        .click();
      const cells = page.locator(".block-table__cell");
      await cells.first().click();
      await page.keyboard.press("ArrowDown");
      await expect(cells.nth(3)).toBeFocused();
      await page.keyboard.insertText("表内");
      await page.keyboard.press("Enter");
      await page.keyboard.insertText("换行");
      await expect.poll(() => cells.nth(3).innerText()).toBe("表内\n换行");
      await cells.last().click();
      await page.keyboard.press(key);
      await page.keyboard.insertText("表外");
      await expect(body(page)).toHaveText("表外");
      await expect(cells).toHaveCount(6);
      await expect
        .poll(async () => (await doc.read()).model.blocks.at(-1)?.content?.text)
        .toBe("表外");
      await page.reload();
      await expect.poll(() => cells.nth(3).innerText()).toBe("表内\n换行");
      await expect(body(page)).toHaveText("表外");
    },
  );
}
for (const label of [
  "分隔线",
  "引用块",
  "高亮内容块",
  "待办事项",
  "公式 (LaTeX)",
  "文档目录",
  "倒计时",
  "图片",
  "附件",
  "链接块",
]) {
  test(label + "下方可以继续输入且刷新保留", async ({ doc, page }) => {
    await doc.open();
    const file = ["图片", "附件"].includes(label)
      ? page.waitForEvent("filechooser")
      : null;
    await gutter(page, label);
    if (file)
      await (
        await file
      ).setFiles(
        label === "图片"
          ? { name: "说明.png", mimeType: "image/png", buffer: mediaPng }
          : {
              name: "附录.txt",
              mimeType: "text/plain",
              buffer: Buffer.from("appendix"),
            },
      );
    if (label === "链接块") {
      const dialog = page.getByRole("dialog");
      await dialog.getByLabel("链接地址").fill("https://example.org/block");
      await dialog.getByRole("button", { name: "确定" }).click();
    }
    await expect(after(page)).toHaveCount(1);
    if (label === "分隔线")
      await page
        .getByRole("button", { name: "分割线", exact: true })
        .press("Enter");
    else if (["引用块", "高亮内容块", "链接块"].includes(label)) {
      await body(page).click();
      await page.keyboard.press("End");
      await page.keyboard.press("ArrowDown");
    } else if (["图片", "附件", "文档目录"].includes(label))
      await clickBelow(page);
    else await after(page).click();
    await expect(body(page)).toBeFocused();
    await page.keyboard.insertText("下方正文");
    await expect
      .poll(async () => (await doc.read()).model.blocks.at(-1)?.content?.text)
      .toBe("下方正文");
    await page.reload();
    await expect(body(page)).toHaveText("下方正文");
    await expect(rows(page).last()).toHaveClass(/block-row--paragraph/);
    await expect(after(page)).toHaveCount(1);
  });
}

for (const layout of ["分页", "宽屏"]) {
  test(
    layout + "中由 Markdown 转为唯一代码块，点纸张继续输入",
    async ({ doc, page }) => {
      await doc.open();
      await page
        .locator(".statusbar__seg-btn")
        .filter({ hasText: new RegExp("^" + layout + "$") })
        .click();
      await body(page).click();
      await page.keyboard.insertText("\x60\x60\x60ts");
      await page.keyboard.press("Enter");
      await expect(code(page)).toBeFocused();
      await page.keyboard.insertText("console.log(1)");
      await expect(rows(page)).toHaveCount(1);
      await clickBelow(page);
      await page.keyboard.insertText("代码说明");
      await expect(body(page)).toHaveText("代码说明");
      await expect(rows(page)).toHaveCount(2);
      await expect
        .poll(async () =>
          (await doc.read()).model.blocks.map((b) => b.content?.text),
        )
        .toEqual(["console.log(1)", "代码说明"]);
    },
  );
}
test("代码块底部留白可以继续写，下一段若是标题则保留原级和原文", async ({
  doc,
  page,
  request,
}) => {
  const first = (await doc.read()).model.blocks[0]!;
  await seed(request, doc.id, [
    {
      type: "insertBlock",
      index: 1,
      block: {
        ...first,
        id: "title",
        kind: { type: "heading", level: 2 },
        content: { text: "后续章节", runs: [] },
      },
    },
  ]);
  await doc.open();
  await gutter(page, "代码块");
  await code(page).fill("x = 1");
  await expect(
    page
      .locator(".code-block")
      .getByRole("button", { name: "在此块下方继续正文" }),
  ).toHaveText(/继续正文/);
  const card = page.locator(".code-block");
  const rect = (await card.boundingBox())!;
  await page.mouse.click(rect.x + 100, rect.y + rect.height + 8);
  await page.keyboard.insertText("新的正文");
  await expect(rows(page).nth(2).locator(".block-row__content")).toHaveText(
    "新的正文",
  );
  await expect(rows(page).last()).toHaveClass(/block-row--heading-2/);
  await expect(body(page)).toHaveText("后续章节");
});

for (const compact of [false, true]) {
  test(
    (compact ? "简约插入" : "快捷插入") +
      "菜单关闭后光标在代码框，续写不要求重新聚焦",
    async ({ doc, page }) => {
      await doc.open();
      if (compact) {
        await page.getByRole("button", { name: "工具栏切换" }).click();
        await page.getByRole("menuitem", { name: "简约工具栏" }).click();
      }
      await body(page).click();
      await page
        .getByRole("button", {
          name: compact ? "插入内容" : "插入菜单",
          exact: true,
        })
        .click();
      const menu = page.getByRole("menu", {
        name: compact ? "插入内容" : "快捷插入菜单",
      });
      await menu.getByRole("menuitem", { name: "代码块", exact: true }).click();
      await expect(menu).toBeHidden();
      await expect(code(page)).toBeFocused();
      await page.keyboard.insertText("x = 5");
      await page.keyboard.press("ArrowDown");
      await page.keyboard.insertText("结果");
      await expect
        .poll(async () =>
          (await doc.read()).model.blocks.map((b) => b.content?.text),
        )
        .toEqual(["", "x = 5", "结果"]);
    },
  );
}

for (const [label, item] of [
  ["电子签名", null],
  ["文档控件", "日期选择器控件"],
  ["形状", "矩形说明框"],
] as const) {
  test(label + "下方可接写，保留已插入的对象", async ({ doc, page }) => {
    await doc.open();
    await insert(page, label);
    if (item)
      await page.getByRole("menuitem", { name: item, exact: true }).click();
    await expect(after(page)).toHaveCount(1);
    await expect.poll(async () => (await doc.read()).model.root.length).toBe(2);
    const before = (await doc.read()).model.blocks[1]!;
    await after(page).click();
    await expect(body(page)).toBeFocused();
    await page.keyboard.insertText("接写");
    await expect
      .poll(async () => (await doc.read()).model.blocks[2]?.content?.text)
      .toBe("接写");
    expect((await doc.read()).model.blocks[1]).toEqual(before);
  });
}

for (const [label, kind, presentation] of [
  ["大纲标题", { type: "heading", level: 2 }, {}],
  ["命名标题", { type: "paragraph" }, { namedStyle: { name: "AgentBuffTitle" } }],
  ["多级列表", { type: "paragraph" }, { list: { kind: "bullet", level: 2 } }],
  ["页面容器", { type: "page" }, {}],
  ["分栏容器", { type: "columns" }, {}],
  ["单栏容器", { type: "column" }, {}],
] as const) {
  test(label + "后续写不继承样式，原块和子树保持不变", async ({
    doc, page, request,
  }) => {
    const first = (await doc.read()).model.blocks[0]!;
    const container = ["page", "columns", "column"].includes(kind.type);
    await seed(request, doc.id, [
      {
        type: "insertBlock",
        index: 1,
        block: {
          ...first, id: "source", kind,
          presentation: { ...first.presentation, ...presentation },
          content: container ? null : { text: "保留原文", runs: [] },
        },
      },
      ...(container ? [{
        type: "insertBlock" as const, parentId: "source", index: 0,
        block: { ...first, id: "child", content: { text: "保留子段", runs: [] } },
      }] : []),
    ]);
    const before = (await doc.read()).model;
    await doc.open();
    await after(page).click();
    await expect(body(page)).toBeFocused();
    await page.keyboard.insertText("继续正文");
    await expect.poll(async () => {
      const { model } = await doc.read();
      return model.blocks.find(b => b.id === model.root[2])?.content?.text;
    }).toBe("继续正文");
    const { model } = await doc.read();
    expect(model.root).toEqual([first.id, "source", expect.any(String)]);
    expect(model.blocks.filter(b => b.id !== model.root[2])).toEqual(before.blocks);
    const added = model.blocks.find(b => b.id === model.root[2])!;
    expect(added.kind).toEqual({ type: "paragraph" });
    expect(added.presentation).toEqual(first.presentation);
    await page.reload();
    await expect(body(page)).toHaveText("继续正文");
  });
}

for (const mode of ["专业", "简约"]) {
  test(mode + "栏用三个反引号和空格创建代码块，直接写代码后接正文", async ({
    doc, page,
  }) => {
    await doc.open();
    if (mode === "简约") {
      await page.getByRole("button", { name: "工具栏切换" }).click();
      await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    }
    await body(page).click();
    await page.keyboard.type("``` ");
    await expect(code(page)).toBeFocused();
    await page.keyboard.insertText("x = 42");
    await page.keyboard.press(mode === "专业" ? "ArrowDown" : "ControlOrMeta+Enter");
    await expect(body(page)).toBeFocused();
    await page.keyboard.insertText("运行结果");
    await expect.poll(async () => {
      const { model } = await doc.read();
      return model.root.map(id => {
        const block = model.blocks.find(b => b.id === id)!;
        return [block.kind.type, block.content?.text];
      });
    }).toEqual([["code", "x = 42"], ["paragraph", "运行结果"]]);
    await page.reload();
    await expect(code(page)).toHaveValue("x = 42");
    await expect(body(page)).toHaveText("运行结果");
  });
}
