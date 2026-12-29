import {
  test,
  expect,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import { unzipSync, strFromU8 } from "fflate";
import { setup, select, sample, api } from "../support/formattedDocument.js";
import { seedTable, selectText } from "./table-fixture.js";
import {
  createDocumentFixture,
  openDocument,
  deleteFixture,
} from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";
import type { RichText } from "@open-office/schema/artifact";

const text = "前🙂重庆银行ABC后";
const labels = ["chóng", "qìng", "yín", "háng"];
const check = (label: string, area = "拼音指南 · 上方注音") =>
  checkedControl("文档", area, label);
const tones = (rich: RichText) =>
  Array.from(
    rich.text,
    (_, i) => rich.runs.find((r) => r.start <= i && r.end > i)?.style.phonetic,
  ).filter(Boolean);
async function start(page: Page, request: APIRequestContext) {
  const t = await setup(page, request);
  const dialog = page.getByRole("dialog", { name: "拼音指南" });
  const action = async (name: string) => {
    await t.button("拼音指南").click();
    await page.getByRole("menuitem", { name, exact: true }).click();
  };
  const guide = async () => {
    await action("拼音指南");
    await expect(dialog).toBeVisible();
    return dialog;
  };
  try {
    await select(t.body, 0, Array.from(sample).length);
    await t.commit(() => page.keyboard.insertText(text));
    await select(t.body, 2, 6);
    return {
      ...t,
      action,
      guide,
      dialog,
      apply: () =>
        t.commit(() => dialog.getByRole("button", { name: "应用" }).click()),
    };
  } catch (error) {
    await t.remove();
    throw error;
  }
}

test("拼音指南识别多音字，保留原文、加粗和标量位置，支持重做、单字纠音与移除", async ({
  page,
  request,
}, info) => {
  const t = await start(page, request);
  try {
    const before = await t.commit(() => t.button("加粗").click());
    await select(t.body, 2, 6);
    const dialog = await t.guide();
    expect(
      await dialog
        .locator("input")
        .evaluateAll((ns) => ns.map((n) => (n as HTMLInputElement).value)),
    ).toEqual(labels);
    await info.attach("phonetic-settings", {
      body: await dialog.screenshot(),
      contentType: "image/png",
    });
    const rich = await t.apply();
    expect(rich.text).toBe(text);
    expect(tones(rich)).toEqual(labels);
    expect(
      rich.runs.filter((r) => r.style.phonetic).every((r) => r.style.bold),
    ).toBeTruthy();
    await expect(t.body).toHaveText(text);
    await expect(t.body.locator("ruby")).toHaveCount(4);
    expect(await t.commit(() => t.button("撤销").click())).toEqual(before);
    expect(await t.commit(() => t.button("重做").click())).toEqual(rich);
    await select(t.body, 5, 6);
    await t.guide();
    const input = dialog.locator("input");
    await expect(input).toHaveValue("háng");
    await input.fill("x ing");
    await expect(dialog.getByRole("button", { name: "应用" })).toBeDisabled();
    await input.fill("xíng");
    expect(tones(await t.apply())).toEqual([...labels.slice(0, 3), "xíng"]);
    await select(t.body, 5, 6);
    await t.guide();
    await expect(input).toHaveValue("xíng");
    await dialog.getByRole("button", { name: "重新识别" }).click();
    await expect(input).toHaveValue("háng");
    await dialog.getByRole("button", { name: "取消" }).click();
    await select(t.body, 5, 6);
    const clear = await t.commit(() => t.action("移除上方注音"));
    expect(tones(clear)).toEqual(labels.slice(0, 3));
    expect(clear.text).toBe(text);
    await select(t.body, 2, 6);
    await t.guide();
    expect(
      await t.commit(() =>
        dialog.getByRole("button", { name: "移除全部注音" }).click(),
      ),
    ).toEqual(before);
    for (const name of ["应用", "重新识别", "取消", "移除全部注音"])
      check(name);
    for (const name of ["拼音指南", "移除上方注音"])
      check(name, "开始 · 拼音指南");
  } finally {
    await t.remove();
  }
});

test("拼音指南切换声调、留空跳字，取消不提交，输入新字不继承读音", async ({
  page,
  request,
}) => {
  const t = await start(page, request);
  try {
    const before = await t.read();
    const d = await t.guide();
    const tone = d.getByRole("combobox", { name: "声调" });
    for (const [value, expected] of [
      ["num", "hang2"],
      ["none", "hang"],
      ["symbol", "háng"],
    ]) {
      await tone.selectOption(value);
      await expect(d.locator("input").last()).toHaveValue(expected);
    }
    await d.getByRole("button", { name: "关闭" }).click();
    expect(await t.read()).toEqual(before);
    await select(t.body, 2, 6);
    await t.guide();
    await page.keyboard.press("Escape");
    await expect(d).toBeHidden();
    await select(t.body, 2, 6);
    await t.guide();
    await d.locator("input").nth(1).fill("");
    const rich = await t.apply();
    expect(tones(rich)).toEqual(["chóng", "yín", "háng"]);
    await select(t.body, 6, 6);
    const next = await t.commit(() => page.keyboard.insertText("字"));
    expect(next.text).toEqual("前🙂重庆银行字ABC后");
    expect(tones(next)).toEqual(tones(rich));
    check("关闭");
    check("声调");
    check("逐字读音");
    for (const label of [
      "标注声调（pīn）",
      "数字声调（pin1）",
      "无声调（pin）",
    ])
      check(label, "拼音指南 · 声调");
  } finally {
    await t.remove();
  }
});

test("注音经过保存、查找、HTML、DOCX 回导与打印预览仍与原文分离", async ({
  page,
  request,
}, info) => {
  const t = await start(page, request);
  try {
    await t.guide();
    const content = await t.apply();
    await page.reload();
    await expect(t.body.locator("ruby")).toHaveCount(4);
    await expect(t.body).toHaveText(text);
    await info.attach("phonetic-editor", {
      body: await t.body.screenshot(),
      contentType: "image/png",
    });
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "查找", exact: true })
      .click();
    await page.getByRole("searchbox", { name: "查找内容" }).fill("重庆银行");
    await expect(page.locator(".document-find output")).toHaveText("1/1");
    await page.keyboard.press("Escape");
    const html = await (await request.get(t.url + "/export/html")).text();
    expect(html).toContain("<ruby>行<rt>háng</rt></ruby>");
    await info.attach("phonetic.html", {
      body: Buffer.from(html),
      contentType: "text/html",
    });
    const bytes = await (await request.get(t.url + "/export/docx")).body();
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]);
    expect(xml.split("<w:ruby>")).toHaveLength(5);
    expect(xml).toContain("<w:rubyBase>");
    const mimeType =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    await info.attach("phonetic.docx", { body: bytes, contentType: mimeType });
    const imported = await request.post(api + "import", {
      multipart: { file: { name: "phonetic.docx", mimeType, buffer: bytes } },
    });
    expect(imported.ok()).toBeTruthy();
    const { id } = await imported.json();
    try {
      const back = (await (await request.get(api + id + "/snapshot")).json())
        .artifact.payload.data.blocks[0].content;
      expect(back.text).toBe(text);
      expect(tones(back)).toEqual(tones(content));
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
    await page.getByRole("tab", { name: "视图", exact: true }).click();
    await page
      .locator(".doc-ribbon__card")
      .getByRole("button", { name: "分页预览", exact: true })
      .click();
    const paper = page
      .getByRole("dialog", { name: "分页预览" })
      .locator(".document-preview__paper")
      .first();
    await expect(paper.locator("ruby")).toHaveCount(4);
    await info.attach("phonetic-preview", {
      body: await page.screenshot({ animations: "disabled" }),
      contentType: "image/png",
    });
    if (page.context().browser()?.browserType().name() === "chromium") {
      await page.evaluate(() => {
        window.print = () => {
          document.documentElement.dataset.printed = "yes";
        };
      });
      await page
        .getByRole("dialog", { name: "分页预览" })
        .getByRole("button", { name: "打印 / 另存 PDF" })
        .click();
      await expect(page.locator("html")).toHaveAttribute("data-printed", "yes");
      await page.emulateMedia({ media: "print" });
      await expect(page.locator("#document-preview-print ruby")).toHaveCount(4);
      const pdf = await page.pdf({
        printBackground: true,
        preferCSSPageSize: true,
      });
      await info.attach("phonetic.pdf", {
        body: pdf,
        contentType: "application/pdf",
      });
    }
  } finally {
    await t.remove();
  }
});

test("在单元格内只选中行字，读取相邻字判断多音字并可撤销", async ({
  page,
  request,
}) => {
  const file = await createDocumentFixture(request, "表格注音");
  try {
    await seedTable(request, file.artifactId, () => ({
      text: "前🙂银行后",
      runs: [],
    }));
    await openDocument(page, file.artifactId);
    const cells = page.locator('[data-block-id="table"] td');
    await selectText(cells.first(), 3, 4);
    const bar = page.locator(".doc-ribbon__card");
    await bar.getByRole("button", { name: "拼音指南" }).click();
    await page.getByRole("menuitem", { name: "拼音指南" }).click();
    const d = page.getByRole("dialog", { name: "拼音指南" });
    await expect(d.locator("input")).toHaveValue("háng");
    await d.getByRole("button", { name: "应用" }).click();
    await expect(cells.locator("ruby")).toHaveCount(1);
    await expect(cells.first().locator("ruby")).toHaveText("行");
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await bar.getByRole("button", { name: "撤销", exact: true }).click();
    await expect(cells.locator("ruby")).toHaveCount(0);
  } finally {
    await deleteFixture(request, file);
  }
});

test("中文富文本剪贴板保留上方注音，纯文本只有原字", async ({
  page,
  request,
}) => {
  const t = await start(page, request);
  try {
    await t.guide();
    await t.apply();
    await select(t.body, 2, 6);
    const data = await t.body.evaluate((el) => {
      const clipboardData = new DataTransfer();
      el.dispatchEvent(
        new ClipboardEvent("copy", {
          bubbles: true,
          cancelable: true,
          clipboardData,
        }),
      );
      return {
        html: clipboardData.getData("text/html"),
        plain: clipboardData.getData("text/plain"),
      };
    });
    expect(data.plain).toBe("重庆银行");
    expect(data.html).toContain("<rt>háng</rt>");
    await select(t.body, 0, Array.from(text).length);
    const rich = await t.commit(() =>
      t.body.evaluate((el, data) => {
        const clipboardData = new DataTransfer();
        clipboardData.setData("text/html", data.html);
        clipboardData.setData("text/plain", data.plain);
        el.dispatchEvent(
          new ClipboardEvent("paste", {
            bubbles: true,
            cancelable: true,
            clipboardData,
          }),
        );
      }, data),
    );
    expect(rich.text).toBe(data.plain);
    expect(tones(rich)).toEqual(labels);
  } finally {
    await t.remove();
  }
});

test("长段落分组校音，跨组修改一次保存并可整体撤销", async ({
  page,
  request,
}) => {
  const t = await start(page, request);
  try {
    const long = "重庆银行".repeat(36);
    await select(t.body, 0, Array.from(text).length);
    const before = await t.commit(() => page.keyboard.insertText(long));
    await select(t.body, 0, long.length);
    const d = await t.guide();
    await expect(d.locator("input")).toHaveCount(24);
    await d.locator("input").first().fill("zhòng");
    await d.getByRole("button", { name: "下一组" }).click();
    await d.locator("input").last().fill("xíng");
    await d.getByRole("button", { name: "上一组" }).click();
    await expect(d.locator("input").first()).toHaveValue("zhòng");
    const rich = await t.apply();
    expect(rich.text).toBe(long);
    expect(tones(rich)).toHaveLength(long.length);
    expect(tones(rich)[47]).toBe("xíng");
    expect(await t.commit(() => t.button("撤销").click())).toEqual(before);
    check("上一组");
    check("下一组");
  } finally {
    await t.remove();
  }
});

test("拼音指南菜单的字符转换只改选区，保留两侧格式及原字注音", async ({
  page,
  request,
}) => {
  const t = await start(page, request);
  try {
    const str = "前Ab ix３Ａ后";
    await select(t.body, 0, Array.from(text).length);
    await t.commit(() => page.keyboard.insertText(str));
    await select(t.body, 0, 1);
    await t.guide();
    const before = await t.apply();
    for (const [name, replacement] of [
      ["全部大写 (ABC)", "AB IX３Ａ"],
      ["全部小写 (abc)", "ab ix３ａ"],
      ["首字母大写 (Abc)", "Ab Ix３Ａ"],
      ["全角转半角", "Ab ix3A"],
      ["半角转全角", "Ａｂ　ｉｘ３Ａ"],
      ["带圈字符（1→① / A→Ⓐ）", "Ⓐⓑ ⓘⓧ３Ａ"],
    ]) {
      await select(t.body, 1, str.length - 1);
      const next = await t.commit(() => t.action(name));
      expect(next.text).toBe("前" + replacement + "后");
      expect(tones(next)).toEqual(["qián"]);
      expect(await t.commit(() => t.button("撤销").click())).toEqual(before);
      check(name, "开始 · 拼音指南");
    }
    await select(t.body, str.length - 1, str.length);
    const bracket = await t.commit(() => t.action("括号注音（写入正文）"));
    expect(bracket.text).toBe(str + "(hòu)");
    expect(tones(bracket)).toEqual(["qián"]);
    check("括号注音（写入正文）", "开始 · 拼音指南");
  } finally {
    await t.remove();
  }
});
