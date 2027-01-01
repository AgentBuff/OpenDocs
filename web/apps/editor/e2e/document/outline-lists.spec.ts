import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import {
  expect,
  test,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import type {
  SnapshotEnvelope,
  DocumentCommand,
} from "@open-office/schema/artifact";
import { checkedControl } from "../support/toolbarChecks.js";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const numeric = [
  ["数字加顿号", "1、", "1、", "1、", "2、"],
  ["数字字母罗马分级", "1.", "a.", "i.", "2."],
  ["数字字母罗马平齐", "1.", "a.", "i.", "2."],
  ["括号数字字母罗马", "(1)", "a.", "i.", "(2)"],
  ["逐级数字", "1.", "1.1.", "1.1.1.", "2."],
  ["逐级数字平齐", "1.", "1.1.", "1.1.1.", "2."],
  ["章与中文序号", "第一章", "一、", "1.", "第二章"],
  ["章与逐级数字", "第一章", "1.1.", "1.1.1.", "第二章"],
  ["章节条款", "第一章", "第一节", "第一条", "第二章"],
  ["中文数字字母", "一、", "1、", "a)", "二、"],
  ["中文数字括号", "一、", "1.", "(1)", "二、"],
  ["括号中文分级", "(一)", "1.", "(1)", "(二)"],
];
const bullets = [
  ["圆点分级", "●○■●"],
  ["方块分级", "■○■■"],
  ["菱形分级", "◆■◆◆"],
  ["空心圆分级", "○■◆○"],
  ["箭头分级", "➢○■➢"],
  ["对勾分级", "✓●◆✓"],
  ["花菱分级", "❖➢■❖"],
  ["圆方菱分级", "●■◆●"],
].map(([name, icons]) => [name, ...icons]);
const labels = ["项目概览", "本期工作", "交付清单", "下期计划", "范围之外"];

async function prepare(
  page: Page,
  request: APIRequestContext,
  id: string,
  bullet = false,
) {
  const url = api + id;
  async function read() {
    const r = await request.get(url + "/snapshot");
    const { artifact } = (await r.json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("document expected");
    return {
      revision: artifact.revision,
      blocks: artifact.payload.data.blocks,
    };
  }
  const { revision, blocks } = await read();
  const first = blocks[0];
  const commands: DocumentCommand[] = labels.map((text, i) => {
    const content = { text, runs: [] };
    if (i === 0)
      return { type: "replaceBlockText", blockId: first.id, content };
    const level = [0, 1, 2, 0, 0][i];
    return {
      type: "insertBlock",
      index: i,
      block: {
        ...first,
        id: "item-" + i,
        content,
        presentation: {
          ...first.presentation,
          indentStart: level,
          list: level ? { kind: "ordered", level } : null,
        },
      },
    };
  });
  const transactionId = crypto.randomUUID();
  const r = await request.post(url + "/transactions", {
    headers: {
      "if-match": '"' + revision + '"',
      "x-transaction-id": transactionId,
    },
    data: {
      protocolVersion: 1,
      artifactId: id,
      baseRevision: revision,
      transactionId,
      intentId: crypto.randomUUID(),
      actorId: "list-fixture",
      origin: "local",
      commands: commands.map((payload) => ({
        commandId: crypto.randomUUID(),
        typeId: "document." + payload.type,
        payload,
      })),
    },
  });
  expect(r.ok(), await r.text()).toBeTruthy();
  await openDocument(page, id);
  const rows = page.locator(".block-row__content"),
    markers = page.locator(".block-row__list-marker");
  await expect(rows).toHaveText(labels);
  async function select() {
    await rows.first().focus();
    await rows.evaluateAll((items) => {
      const range = document.createRange();
      range.selectNodeContents(items[0]);
      range.setEndAfter(items[3].lastChild!);
      window.getSelection()!.removeAllRanges();
      window.getSelection()!.addRange(range);
      document.dispatchEvent(new Event("selectionchange"));
    });
  }
  const button = (name: string) =>
    page.getByRole("button", { name, exact: true });
  const title = bullet ? "项目符号库" : "数字编号库";
  const menu = page.getByRole("menu", { name: title, exact: true });
  const area = "开始 · " + title;
  const open = () =>
    button((bullet ? "项目符号" : "数字编号") + "更多选项").click();
  const choose = async (name: string, preserveLevels = false) => {
    await open();
    await menu.getByRole("menuitemradio", { name, exact: true }).click({modifiers:preserveLevels ? ["Shift"] : []});
  };
  async function commit(run: () => Promise<unknown>) {
    const before = await read();
    await run();
    await expect
      .poll(async () => (await read()).revision)
      .toBe(before.revision + 1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    return (await read()).blocks;
  }
  return {
    read,
    select,
    commit,
    open,
    choose,
    area,
    menu,
    button,
    markers,
    rows,
    url,
  };
}

for (const bullet of [true, false]) {
  const title = bullet ? "项目符号" : "编号";
  test(
    title + "三层预设逐个写入、同级续排、跨段还原与重开",
    async ({ page, request }, info) => {
      test.setTimeout(120000);
      const file = await createDocumentFixture(request, "多级" + title);
      try {
        const t = await prepare(page, request, file.artifactId, bullet);
        const options = bullet ? bullets : numeric;
        await t.select();
        await t.open();
        await info.attach(bullet ? "bullets.png" : "numbers.png", {
          body: await t.menu.screenshot(),
          contentType: "image/png",
        });
        await page.keyboard.press("Escape");
        for (const [name, ...expected] of options) {
          await t.select();
          const blocks = await t.commit(() => t.choose(name, !bullet));
          expect(blocks.map((b) => b.presentation.list?.level)).toEqual([
            0,
            1,
            2,
            0,
            undefined,
          ]);
          expect(blocks[0].presentation.list?.levels).toHaveLength(9);
          expect(blocks.map((b) => b.content?.text)).toEqual(labels);
          await expect(t.markers).toHaveText(expected);
          if (name === "逐级数字" || name === "逐级数字平齐") {
            const xs = await t.markers.evaluateAll((els) =>
              els.map((el) => el.getBoundingClientRect().left),
            );
            expect(xs[2] - xs[0]).toBeCloseTo(
              name === "逐级数字" ? 880 / 15 : 0,
              0,
            );
          }
          checkedControl("文档", t.area, name);
        }
        await page.reload();
        await expect(t.markers).toHaveText(options.at(-1)!.slice(1));
        await t.select();
        await t.open();
        const selected = t.menu.getByRole("menuitemradio", { checked: true });
        await expect(selected).toHaveAccessibleName(options.at(-1)![0]);
        const previous = await t.read();
        await selected.click();
        await expect(t.menu).toBeHidden();
        expect(await t.read()).toEqual(previous);
        for (const clear of bullet
          ? ["无项目符号"]
          : ["无编号", "无多级编号"]) {
          await t.select();
          await t.commit(() => t.choose(clear));
          await expect(t.markers).toHaveCount(0);
          checkedControl("文档", t.area, clear);
          await t.commit(() => t.button("撤销").click());
          await expect(t.markers).toHaveText(options.at(-1)!.slice(1));
        }
      } finally {
        await deleteFixture(request, file);
      }
    },
  );
}

for (const bullet of [false, true]) {
  const title = bullet ? "自定义符号列表" : "自定义编号列表";
  const label = bullet ? "自定义项目符号" : "自定义编号";
  test(
    title + "九级、单位换算、标记字体、取消、文档输出与回读",
    async ({ page, request }, info) => {
      const file = await createDocumentFixture(request, title);
      try {
        const t = await prepare(page, request, file.artifactId, bullet);
        const before = await t.read();
        const dialog = page.getByRole("dialog", { name: title });
        const b = (name: string) =>
          dialog.getByRole("button", { name, exact: true });
        const field = (name: string) =>
          dialog.getByLabel(name, { exact: true });
        const area = "开始 · " + title;
        const check = (...names: string[]) =>
          names.forEach((n) => checkedControl("文档", area, n));
        async function open() {
          await t.select();
          await t.open();
          await t.menu
            .getByRole("menuitem", { name: label, exact: true })
            .click();
          await expect(dialog).toBeVisible();
        }
        await open();
        await b("多级").click();
        await b("单级").click();
        await field("标记格式").fill("测试");
        await expect(dialog.locator("section span")).toHaveText([
          "测试",
          "测试",
          "测试",
        ]);
        await b("取消").click();
        expect(await t.read()).toEqual(before);
        check("单级", "取消");
        await open();
        await b("多级").click();
        for (let i = 9; i > 0; i--) {
          const name = "第" + i + "级";
          await b(name).click();
          await expect(b(name)).toHaveAttribute("aria-pressed", "true");
          check(name);
        }
        if (bullet) {
          for (const icon of ["●", "○", "■", "◆", "➢", "✓", "❖"]) {
            const name = "使用符号 " + icon;
            await b(name).click();
            await expect(field("标记格式")).toHaveValue(icon);
            await expect(dialog.locator("section span").first()).toHaveText(
              icon,
            );
            check(name);
          }
          await field("标记格式").fill("✦");
        } else {
          await field("编号样式").selectOption("chineseCounting");
          await field("起始编号").fill("3");
          await field("标记格式").fill("第%1章");
        }
        await b("第2级").click();
        await field("标记格式").fill("%3");
        await expect(b("确定")).toBeDisabled();
        if (bullet) await field("标记格式").fill("※");
        else {
          await field("编号样式").selectOption("upperRoman");
          await field("标记格式").fill("%2)");
          await field("包含的级别编号来自").selectOption("1");
          await expect(dialog.locator("section span").nth(1)).toHaveText(
            "三.I)",
          );
          await field("正规形式编号").check();
          await expect(dialog.locator("section span").nth(1)).toHaveText(
            "3.1)",
          );
        }
        for (const [key, val] of [
          ["编号位置", "16"],
          ["文本缩进位置", "55"],
        ]) {
          await field(key + "单位").selectOption("磅");
          await field(key).fill(val);
        }
        await field("对齐位置").selectOption("center");
        await field("编号之后").selectOption("nothing");
        await expect(field("制表位添加位置")).toHaveCount(0);
        await field("编号之后").selectOption("tab");
        await field("制表位添加位置").check();
        await field("制表位单位").selectOption("英寸");
        await field("制表位").fill("0.9");
        await field("标记字体").selectOption("宋体");
        await field("标记字号").fill("16");
        await field("加粗").check();
        await field("倾斜").check();
        await field("标记颜色").fill("#334477");
        await b("自动颜色").click();
        await expect(field("标记颜色")).toHaveValue("#222222");
        check("自动颜色");
        await field("标记颜色").fill("#2558bb");
        await info.attach(
          bullet ? "symbol-settings.png" : "number-settings.png",
          { body: await dialog.screenshot(), contentType: "image/png" },
        );
        const result = await t.commit(() => b("确定").click());
        const expectLabels = bullet
          ? ["✦", "※", "■", "✦"]
          : ["第三章", "3.1)", "i.", "第四章"];
        await expect(t.markers).toHaveText(expectLabels);
        expect(result[1].presentation.list?.levels?.[1]).toMatchObject({
          indent: 320,
          textIndent: 1100,
          tab: 1296,
          align: "center",
          bold: true,
          italic: true,
          font: "宋体",
          sizePt: 16,
          color: "#2558bb",
          suffix: "tab",
        });
        await expect(t.markers.nth(1)).toHaveCSS("color", "rgb(37, 88, 187)");
        expect(result.map((block) => block.content?.text)).toEqual(labels);
        checkedControl("文档", t.area, label);
        check(
          "多级",
          "确定",
          "标记格式",
          "编号位置单位",
          "编号位置",
          "文本缩进位置",
          "文本缩进位置单位",
          "制表位添加位置",
          "制表位",
          "制表位单位",
          "对齐位置",
          "编号之后",
          "标记字体",
          "标记字号",
          "加粗",
          "倾斜",
          "标记颜色",
        );
        if (!bullet)
          check("起始编号", "正规形式编号", "编号样式", "包含的级别编号来自");
        await t.commit(() => t.button("撤销").click());
        expect((await t.read()).blocks).toEqual(before.blocks);
        await t.commit(() => t.button("重做").click());
        await page.reload();
        await expect(t.markers).toHaveText(expectLabels);
        await info.attach(bullet ? "symbol-body.png" : "number-body.png", {
          body: await page
            .locator(".block-editor__page-body")
            .first()
            .screenshot(),
          contentType: "image/png",
        });
        await t.button("分页预览").click();
        const print = page
          .getByRole("dialog", { name: "分页预览" })
          .locator(".document-preview__paper p");
        await expect(print).toHaveText(
          labels.map((txt, i) => (expectLabels[i] ?? "") + txt),
        );
        const html = await (await request.get(t.url + "/export/html")).text();
        expect(html).toContain("color:#2558bb");
        for (const text of expectLabels) expect(html).toContain(text);
        const buffer = await (await request.get(t.url + "/export/docx")).body();
        await info.attach(bullet ? "symbols.docx" : "numbers.docx", {
          body: buffer,
          contentType:
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        });
        const res = await request.post(api + "import", {
          multipart: {
            file: {
              name: "test.docx",
              mimeType:
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
              buffer,
            },
          },
        });
        expect(res.ok(), await res.text()).toBeTruthy();
        const { id } = await res.json();
        try {
          await openDocument(page, id);
          await expect(t.markers).toHaveText(expectLabels);
          await expect(t.rows).toHaveText(labels);
          await expect(t.markers.nth(1)).toHaveCSS("color", "rgb(37, 88, 187)");
        } finally {
          await deleteFixture(request, { artifactId: id, revision: 1 });
        }
      } finally {
        await deleteFixture(request, file);
      }
    },
  );
}

test("自动编号开关跨刷新记忆，手动编号仍可用", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "自动编号");
  try {
    await openDocument(page, file.artifactId);
    const row = page.locator(".block-row__content").first();
    const trigger = page.getByRole("button", { name: "数字编号更多选项" });
    const option = page.getByRole("menuitemcheckbox", { name: "自动编号列表" });
    const markers = page.locator(".block-row__list-marker");
    await row.click();
    await trigger.click();
    await expect(option).toBeChecked();
    await option.click();
    await expect(option).not.toBeChecked();
    await page.keyboard.press("Escape");
    await page.reload();
    await row.click();
    await trigger.click();
    await expect(option).not.toBeChecked();
    await page.keyboard.press("Escape");
    await row.click();
    await row.pressSequentially("1. test");
    await expect(row).toHaveText("1. test");
    await expect(markers).toHaveCount(0);
    await trigger.click();
    await page
      .getByRole("menuitemradio", { name: "逐级数字", exact: true })
      .click();
    await expect(markers).toHaveText(["1."]);
    await trigger.click();
    await page
      .getByRole("menuitemradio", { name: "无编号", exact: true })
      .click();
    await row.fill("");
    await trigger.click();
    await option.click();
    await expect(option).toBeChecked();
    await page.keyboard.press("Escape");
    await row.click();
    await row.pressSequentially("1. test");
    await expect(row).toHaveText("test");
    await expect(markers).toHaveText(["1."]);
    checkedControl("文档", "开始 · 数字编号库", "自动编号列表");
  } finally {
    await deleteFixture(request, file);
  }
});

test("分级计数经 Tab、Shift+Tab 和换行延续，手机菜单可滚动", async ({
  page,
  request,
}, info) => {
  const file = await createDocumentFixture(request, "列表编辑");
  try {
    const t = await prepare(page, request, file.artifactId);
    await t.select();
    await t.commit(() => t.choose("逐级数字"));
    const child = t.rows.nth(2);
    await child.click();
    await child.press("Home");
    await t.commit(() => page.keyboard.press("Shift+Tab"));
    await expect(t.markers).toHaveText(["1.", "1.1.", "1.2.", "2."]);
    await child.press("Home");
    await t.commit(() => page.keyboard.press("Tab"));
    await expect(t.markers).toHaveText(["1.", "1.1.", "1.1.1.", "2."]);
    await child.press("ControlOrMeta+ArrowRight");
    await t.commit(() => page.keyboard.press("Enter"));
    await expect(t.markers).toHaveText([
      "1.",
      "1.1.",
      "1.1.1.",
      "1.1.2.",
      "2.",
    ]);
    await page.keyboard.insertText("新项目");
    await expect(t.rows.nth(3)).toHaveText("新项目");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.setViewportSize({ width: 375, height: 660 });
    await t.open();
    const custom = t.menu.getByRole("menuitem", {
      name: "自定义编号",
      exact: true,
    });
    await custom.scrollIntoViewIfNeeded();
    await expect(custom).toBeInViewport({ ratio: 0.9 });
    await info.attach("number-narrow.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await custom.click();
    const dialog = page.getByRole("dialog", { name: "自定义编号列表" });
    await expect(dialog).toBeVisible();
    expect(
      await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth + 1),
    ).toBe(true);
    await page.keyboard.press("Escape");
    await expect(dialog).toHaveCount(0);
    await page.reload();
    await expect(t.markers).toHaveText([
      "1.",
      "1.1.",
      "1.1.1.",
      "1.1.2.",
      "2.",
    ]);
  } finally {
    await deleteFixture(request, file);
  }
});

test("分享阅读器初次打开和实时更新都按父级计算编号", async ({
  page,
  request,
  browser,
}) => {
  const file = await createDocumentFixture(request, "分级编号只读");
  const viewer = await fixtureMember("viewer-" + crypto.randomUUID());
  const reader = await browser.newPage({
    ...actorSession(actorHeaders(viewer)),
  });
  try {
    const t = await prepare(page, request, file.artifactId);
    await t.select();
    await t.commit(() => t.choose("逐级数字"));
    const share = await request.put(t.url + "/collaborators/" + viewer, {
      data: { role: "viewer" },
    });
    expect(share.ok()).toBeTruthy();
    await reader.goto("/?doc=" + file.artifactId + "&shared=1");
    const paragraph = reader
      .getByRole("article", { name: "文档正文" })
      .locator("p");
    await expect(paragraph.nth(2)).toHaveText("1.1.1.交付清单");
    await t.select();
    await t.commit(() => t.choose("章节条款"));
    await expect(paragraph.nth(3)).toHaveText("第四章下期计划");
    await expect(paragraph.nth(2)).toHaveText("第三章交付清单");
    await t.commit(() => t.button("撤销").click());
    await expect(paragraph.nth(2)).toHaveText("1.1.1.交付清单");
    await t.select();
    await t.commit(() => t.choose("章节条款", true));
    await expect(paragraph.nth(3)).toHaveText("第二章下期计划");
    await expect(paragraph.nth(2)).toHaveText("第一条交付清单");
    await expect(reader.locator("[contenteditable=true]")).toHaveCount(0);
    await t.commit(() => t.button("撤销").click());
    await expect(paragraph.nth(2)).toHaveText("1.1.1.交付清单");
  } finally {
    await reader.close();
    await deleteFixture(request, file);
  }
});

test("说明段后续接多级编号，撤销、重开、DOCX 回读和重新起排", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "跨段编号");
  try {
    const t = await prepare(page, request, file.artifactId);
    await t.select();
    await t.commit(() => t.choose("逐级数字", true));
    await t.rows.nth(3).click();
    await t.commit(() => t.choose("无编号"));
    await expect(t.markers).toHaveText(["1.", "1.1.", "1.1.1."]);
    await t.rows.last().click();
    await t.commit(() => t.choose("逐级数字"));
    await expect(t.markers.last()).toHaveText("1.");
    async function toggle(name: string) {
      await t.rows.last().click();
      await t.open();
      await t.commit(() => t.menu.getByRole("menuitem", { name, exact: true }).click());
      checkedControl("文档", t.area, name);
    }
    await toggle("继续前一列表");
    await expect(t.markers.last()).toHaveText("2.");
    await t.commit(() => t.button("撤销").click());
    await expect(t.markers.last()).toHaveText("1.");
    await toggle("继续前一列表");
    await page.reload();
    await expect(t.markers.last()).toHaveText("2.");
    const exported = await request.get(t.url + "/export/docx");
    expect(exported.ok()).toBe(true);
    const imported = await request.post(api + "import", { multipart: { file: {
      name: "续编.docx", buffer: await exported.body(),
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    } } });
    expect(imported.ok(), await imported.text()).toBe(true);
    const id = (await imported.json()).id;
    try {
      const model = (await (await request.get(api + id + "/snapshot")).json()).artifact.payload.data;
      expect(model.blocks[4].presentation.list).toMatchObject({ level: 0, continuePrevious: true });
    } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
    await toggle("重新开始编号");
    await expect(t.markers.last()).toHaveText("1.");
  } finally { await deleteFixture(request, file); }
});
