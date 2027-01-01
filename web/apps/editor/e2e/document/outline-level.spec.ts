import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { outlineFixture } from "../support/outlineFixture.js";
import { openDocument } from "../support/fixtures.js";
import { expect, test, type Page } from "@playwright/test";
import { api, sample, select, setup } from "../support/formattedDocument.js";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

function dialog(page: Page) {
  const panel = page.getByRole("dialog", { name: "段落", exact: true });
  return {
    panel,
    levels: panel.getByLabel("大纲级别", { exact: true }),
    apply: panel.getByRole("button", { name: "确定", exact: true }),
    side: page.getByRole("complementary", { name: "文档目录" }).locator("li"),
  };
}

test("正文可逐级加入大纲，字号、正文块和文字保持原样", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const { panel, levels, apply, side } = dialog(page);
    const initial = await t.read(),
      first = initial.model.blocks[0];
    const font = await t.body.evaluate((e) => getComputedStyle(e).fontSize);
    await t.button("段落设置").click();
    await expect(levels.locator("option")).toHaveText([
      "正文文本",
      ...Array.from({ length: 9 }, (_, i) => i + 1 + "级"),
    ]);
    await expect(levels).toHaveValue("0");
    await levels.selectOption("9");
    await page.keyboard.press("Escape");
    await expect(panel).toBeHidden();
    expect(await t.read()).toEqual(initial);
    for (let n = 1; n <= 9; n++) {
      await select(t.body);
      await t.button("段落设置").click();
      await expect(levels).toHaveValue(String(n - 1));
      await levels.selectOption(String(n));
      if (n === 3)
        await info.attach("outline-settings.png", {
          body: await panel.screenshot(),
          contentType: "image/png",
        });
      const after = await t.transact(() => apply.click());
      expect(after.model.blocks[0]).toEqual({
        ...first,
        presentation: { ...first.presentation, outlineLevel: n },
      });
      await expect(t.body).toHaveCSS("font-size", font);
      await expect(side).toHaveText([sample]);
      await expect(side).toHaveCSS("padding-left", (n - 1) * 14 + "px");
    }
    const items = async (path: string) =>
      (await (await request.get(t.url + path)).json()).data.items;
    expect(await items("/toc")).toEqual([
      { blockId: first.id, text: sample, level: 9 },
    ]);
    for (const path of [
      "/outline?include=headingPath",
      "/blocks?include=headingPath",
    ]) {
      expect((await items(path))[0]).toMatchObject({
        blockId: first.id,
        outlineLevel: 9,
        headingPath: [sample],
      });
    }
    await page.reload();
    await expect(side).toHaveCSS("padding-left", "112px");
    await side.getByRole("button").click();
    await expect(t.body).toBeFocused();
    await select(t.body);
    await t.button("段落设置").click();
    await expect(levels).toHaveValue("9");
    await levels.selectOption("0");
    await t.transact(() => apply.click());
    await expect(side).toHaveCount(0);
    expect(await items("/toc")).toEqual([]);
    for (const [button, count] of [
      ["撤销", 1],
      ["重做", 0],
    ] as const) {
      await t.transact(() =>
        page.getByRole("button", { name: button, exact: true }).click(),
      );
      await expect(side).toHaveCount(count);
    }
    checkedControl("文档", "开始 · 段落设置", "大纲级别");
  } finally {
    await t.remove();
  }
});

test("标题可设为正文文本，重新套用标题样式后恢复默认大纲级别", async ({
  page,
  request,
}) => {
  await page.setViewportSize({ width: 1920, height: 960 });
  const t = await setup(page, request);
  try {
    const { levels, apply, side } = dialog(page);
    const style = (n: number) =>
      page
        .getByRole("listbox", { name: "快速样式" })
        .getByRole("option", { name: "标题 " + n, exact: true });
    const heading = await t.transact(() => style(2).click());
    await expect(side).toHaveText([sample]);
    await select(t.body);
    await t.button("段落设置").click();
    await expect(levels).toHaveValue("2");
    await levels.selectOption("0");
    const after = await t.transact(() => apply.click());
    expect(after.model.blocks[0].kind).toEqual(heading.model.blocks[0].kind);
    await expect(side).toHaveCount(0);
    await expect(page.locator(".block-row--heading-2")).toHaveCount(1);
    await select(t.body);
    const next = await t.transact(() => style(3).click());
    expect(next.model.blocks[0].presentation.outlineLevel).toBeUndefined();
    await expect(side).toHaveCSS("padding-left", "28px");
    await t.transact(() =>
      page.getByRole("button", { name: "撤销", exact: true }).click(),
    );
    await expect(side).toHaveCount(0);
  } finally {
    await t.remove();
  }
});

test("混合级别保留差异，反向多段选择统一设置并一次撤销", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const { levels, apply, side, panel } = dialog(page);
    await t.button("段落设置").click();
    await levels.selectOption("2");
    await t.transact(() => apply.click());
    await select(t.body);
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ControlOrMeta+ArrowRight");
    await page.keyboard.press("Enter");
    await page.keyboard.insertText("保留原始样式");
    await expect
      .poll(async () => (await t.read()).model.blocks.at(-1)?.content?.text)
      .toBe("保留原始样式");
    await expect(side).toHaveCount(1);
    const open = async () => {
      await t.body.focus();
      await page.locator(".block-row__content").evaluateAll((els) => {
        const text = (i: number) =>
          document.createTreeWalker(els[i], NodeFilter.SHOW_TEXT).nextNode()!;
        window.getSelection()!.setBaseAndExtent(text(1), 2, text(0), 1);
        document.dispatchEvent(new Event("selectionchange"));
      });
      await t.button("段落设置").click();
      await expect(levels).toHaveValue("");
      await expect(levels.locator("option:checked")).toHaveText("多种级别");
    };
    await open();
    await panel.getByLabel("段后单位").selectOption("px");
    await panel.getByLabel("段后", { exact: true }).fill("7");
    const before = await t.transact(() => apply.click());
    expect(before.model.blocks.map((b) => b.presentation.outlineLevel)).toEqual(
      [2, undefined],
    );
    await open();
    await levels.selectOption("3");
    const result = await t.transact(() => apply.click());
    expect(result.model.blocks.map((b) => b.presentation.outlineLevel)).toEqual(
      [3, 3],
    );
    await expect(side).toHaveCount(2);
    const undo = await t.transact(() =>
      page.getByRole("button", { name: "撤销", exact: true }).click(),
    );
    expect(undo.model).toEqual(before.model);
  } finally {
    await t.remove();
  }
});

test("正文大纲与隐藏标题同步到内嵌目录、分页跳转、打印锚点和 DOCX", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const { revision, model } = await t.read(),
      first = model.blocks[0];
    const artifactId = t.url.split("/").at(-1)!;
    const transactionId = crypto.randomUUID();
    const commands: import("@open-office/schema/artifact").DocumentCommand[] = [
      {
        type: "convertBlock",
        blockId: first.id,
        kind: { type: "heading", level: 1 },
      },
      {
        type: "replaceBlockText",
        blockId: first.id,
        content: { text: "城市观察手册", runs: [] },
      },
      {
        type: "setBlockPresentation",
        blockId: first.id,
        patch: { outlineLevel: 0 },
      },
      ...[
        "走访路线",
        "沿河步道与公共空间",
        "桥下广场",
        "记录员在桥下广场和步道入口分别记录早晚人流。",
        "附录",
      ].map(
        (text, i): import("@open-office/schema/artifact").DocumentCommand => ({
          type: "insertBlock",
          index: i + 1,
          block: {
            ...first,
            id: "city-" + i,
            kind:
              i === 0 ? { type: "heading", level: 1 } : { type: "paragraph" },
            content: { text, runs: [] },
            presentation: {
              ...first.presentation,
              spacingBefore: 12,
              lineHeight: 1.5,
              pageBreakBefore: i === 1,
              ...(i === 1
                ? { outlineLevel: 2 }
                : i === 2
                  ? { outlineLevel: 3 }
                  : i === 4
                    ? { outlineLevel: 1 }
                    : {}),
            },
          },
        }),
      ),
    ];
    const response = await request.post(t.url + "/transactions", {
      headers: {
        "If-Match": '"' + revision + '"',
        "x-transaction-id": transactionId,
      },
      data: {
        artifactId,
        transactionId,
        intentId: transactionId,
        baseRevision: revision,
        protocolVersion: 1,
        actorId: "outline-fixture",
        origin: "local",
        commands: commands.map((payload) => ({
          commandId: crypto.randomUUID(),
          typeId: "document." + payload.type,
          payload,
        })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
    await page.reload();
    const { side } = dialog(page);
    const expected = ["走访路线", "沿河步道与公共空间", "桥下广场", "附录"];
    await expect(side).toHaveText(expected);
    await t.body.click();
    await page.getByRole("tab", { name: "引用", exact: true }).click();
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "自定义目录", exact: true })
      .click();
    const toc = page.getByRole("dialog", { name: "设置目录" });
    await toc.getByLabel("目录标题").fill("路线索引");
    await toc.getByLabel("显示级别").selectOption("2");
    await expect(toc.getByLabel("目录预览")).toContainText("3 个标题");
    await t.transact(() =>
      toc.getByRole("button", { name: "插入目录" }).click(),
    );
    const visible = [expected[0], expected[1], expected[3]];
    await expect(
      page.getByLabel("文档内嵌目录").locator(".block-toc__text"),
    ).toHaveText(visible);
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    const buffer = await (await request.get(t.url + "/export/docx")).body();
    await info.attach("outline.docx", { body: buffer, contentType: mimeType });
    const imported = await request.post(api + "import", {
      multipart: { file: { name: "outline.docx", mimeType, buffer } },
    });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const { id } = await imported.json();
    try {
      const items = (await (await request.get(api + id + "/toc")).json()).data
        .items;
      expect(items.map((x: { text: string }) => x.text)).toEqual(expected);
      expect(items.map((x: { level: number }) => x.level)).toEqual([
        1, 2, 3, 1,
      ]);
      const data = (await (await request.get(api + id + "/snapshot")).json())
        .artifact.payload.data;
      expect(data.blocks[0]).toMatchObject({
        kind: { type: "heading", level: 1 },
        presentation: { outlineLevel: 0 },
      });
      expect(data.blocks[3]).toMatchObject({
        kind: { type: "paragraph" },
        presentation: { outlineLevel: 2 },
      });
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await info.attach("outline-editor.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    const paper = preview.locator(".document-preview__paper");
    await expect(preview.getByRole("status")).toHaveText("第 1 / 2 页");
    await expect(paper.locator("[data-toc-number]")).toHaveText([
      "1",
      "2",
      "2",
    ]);
    await info.attach("outline-preview.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await paper.locator('a[data-toc-target="city-1"]').click();
    await expect(preview.getByRole("status")).toHaveText("第 2 / 2 页");
    await page.evaluate(() => {
      window.print = () => {
        document.documentElement.dataset.printed = "yes";
      };
    });
    await preview.getByRole("button", { name: "打印 / 另存 PDF" }).click();
    await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
    await page.emulateMedia({ media: "print" });
    const sheets = page.locator(
      "#document-preview-print .document-preview__paper",
    );
    await expect(sheets).toHaveCount(2);
    await expect(
      sheets.first().locator('a[href="#toc-heading-city-1"]'),
    ).toHaveCount(1);
    await expect(sheets.last().locator("#toc-heading-city-1")).toHaveText(
      expected[1],
    );
    await expect(
      sheets.locator('[id="toc-heading-' + first.id + '"]'),
    ).toHaveCount(0);
    await info.attach("outline.pdf", {
      body: await page.pdf({ preferCSSPageSize: true, printBackground: true }),
      contentType: "application/pdf",
    });
  } finally {
    await t.remove();
  }
});

test("智能大纲在本地预览，可跳过、改级和整批撤销，折叠与跳转不写入", async ({
  page,
  request,
}, info) => {
  const doc = await outlineFixture(request);
  try {
    await openDocument(page, doc.file.artifactId);
    const before = await doc.read();
    const side = page.getByRole("complementary", { name: "文档目录" });
    const button = (name: string) =>
      side.getByRole("button", { name, exact: true });
    const panel = side.getByRole("region", { name: "大纲建议" });
    const options = panel.locator("select");
    const apply = button("应用大纲");
    const sidebarCheck = (name: string) =>
      checkedControl("文档", "大纲侧栏", name);
    const suggestCheck = (name: string) =>
      checkedControl("文档", "智能大纲", name);
    await button("智能大纲").click();
    await expect(options).toHaveCount(6);
    expect(
      await options.evaluateAll((list) =>
        list.map((el) => (el as HTMLSelectElement).value),
      ),
    ).toEqual(["1", "2", "3", "1", "2", "2"]);
    await expect(panel).not.toContainText("已手动排除");
    await info.attach("outline-smart.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await button("取消").click();
    await expect(panel).toBeHidden();
    expect(await doc.read()).toEqual(before);
    sidebarCheck("智能大纲");
    suggestCheck("取消");
    await button("智能大纲").click();
    for (const opt of await options.all()) await opt.selectOption("0");
    await expect(apply).toBeDisabled();
    await apply.evaluate((el) => (el as HTMLButtonElement).click());
    expect(await doc.read()).toEqual(before);
    for (const [i, level] of ["1", "2", "4", "1", "2"].entries())
      await options.nth(i).selectOption(level);
    await apply.click();
    await expect
      .poll(async () => (await doc.read()).revision)
      .toBe(before.revision + 1);
    const after = await doc.read();
    expect(after.model.blocks.map((b) => b.presentation.outlineLevel)).toEqual([
      1,
      2,
      4,
      undefined,
      1,
      2,
      undefined,
      0,
    ]);
    for (const [i, b] of after.model.blocks.entries()) {
      expect(b).toEqual({
        ...before.model.blocks[i],
        presentation: {
          ...before.model.blocks[i].presentation,
          outlineLevel: b.presentation.outlineLevel,
        },
      });
    }
    suggestCheck("第 1 项大纲级别");
    suggestCheck("应用大纲");
    const rows = side.locator("li");
    await expect(rows).toHaveCount(5);
    await button("收起 1.1 沿河步道").click();
    await expect(rows).toHaveCount(4);
    await button("收起 第一章 走访安排").click();
    await expect(rows).toHaveText([
      "第一章 走访安排",
      "第二章 观察结果",
      "（一）工作日",
    ]);
    sidebarCheck("收起 第一章 走访安排");
    await button("展开 第一章 走访安排").click();
    await expect(rows).toHaveCount(4);
    await button("展开 1.1 沿河步道").click();
    await expect(rows).toHaveCount(5);
    sidebarCheck("展开 第一章 走访安排");
    await button("第一章 走访安排").click();
    await expect(page.locator(".block-row__content").first()).toBeFocused();
    sidebarCheck("第一章 走访安排");
    await button("关闭目录").click();
    await expect(side).toBeHidden();
    expect(await doc.read()).toEqual(after);
    sidebarCheck("关闭目录");
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect
      .poll(async () => (await doc.read()).model)
      .toEqual(before.model);
  } finally {
    await doc.remove();
  }
});

test("智能大纲遇到正文变化须重新识别，窄屏可以取消", async ({
  page,
  request,
}) => {
  const doc = await outlineFixture(request);
  try {
    await openDocument(page, doc.file.artifactId);
    const side = page.getByRole("complementary", { name: "文档目录" });
    await side.getByRole("button", { name: "智能大纲" }).click();
    await page.locator(".block-row__content").last().click();
    await page.keyboard.insertText("新");
    await expect(side.getByRole("alert")).toContainText("正文已变化");
    await expect(side.getByRole("button", { name: "应用大纲" })).toHaveCount(0);
    await side.getByRole("button", { name: "重新识别" }).click();
    await expect(side.locator("select")).toHaveCount(6);
    await page.setViewportSize({ width: 375, height: 680 });
    await expect(side).toBeHidden();
    await page.locator(".editor__outline-tab").click();
    await side.getByRole("button", { name: "智能大纲" }).click();
    await expect(side.locator("select")).toHaveCount(6);
    expect(
      await side.evaluate((node) => node.scrollWidth <= node.clientWidth + 1),
    ).toBe(true);
    await side.getByRole("button", { name: "取消" }).click();
    await expect(side.getByRole("region")).toHaveCount(0);
  } finally {
    await doc.remove();
  }
});

test("只读访问者可以浏览大纲，不能生成或提交建议", async ({
  browser,
  request,
  page,
}) => {
  const doc = await outlineFixture(request);
  const user = await fixtureMember("viewer-" + crypto.randomUUID());
  const other = await browser.newPage({
    ...actorSession(actorHeaders(user)),
  });
  try {
    const before = await doc.read();
    await openDocument(page, doc.file.artifactId);
    await page.getByRole("button", { name: "智能大纲" }).click();
    await page.getByRole("button", { name: "应用大纲" }).click();
    await expect
      .poll(async () => (await doc.read()).revision)
      .toBe(before.revision + 1);
    expect(
      (
        await request.put(doc.url + "/collaborators/" + user, {
          data: { role: "viewer" },
        })
      ).ok(),
    ).toBeTruthy();
    const original = await doc.read();
    await other.goto("/?doc=" + doc.file.artifactId);
    const side = other.getByRole("complementary", { name: "文档目录" });
    const body = other.getByRole("article", { name: "文档正文" });
    await expect(body).toContainText("第一章");
    await other.getByRole("button", { name: "大纲", exact: true }).click();
    await expect(side).toBeVisible();
    await expect(side.getByText("第三章 已手动排除")).toHaveCount(0);
    await side.getByRole("button", { name: "收起 第一章 走访安排" }).click();
    await expect(side.getByText("1.1 沿河步道")).toHaveCount(0);
    await side.getByRole("button", { name: "展开 第一章 走访安排" }).click();
    await expect(side.getByText("1.1 沿河步道")).toBeVisible();
    await side
      .getByRole("button", { name: "第二章 观察结果", exact: true })
      .click();
    await expect(
      body.getByRole("heading", { name: "第二章 观察结果" }),
    ).toBeFocused();
    await expect(side.getByRole("button", { name: "智能大纲" })).toHaveCount(0);
    expect(await doc.read()).toEqual(original);
  } finally {
    await other.close();
    await doc.remove();
  }
});
