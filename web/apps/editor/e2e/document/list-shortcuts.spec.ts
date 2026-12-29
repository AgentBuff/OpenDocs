import { expect, type Page } from "@playwright/test";
import { seed } from "../support/documentCommands.js";
import { test, paired } from "../support/threeParagraphs.js";
import { select } from "../support/formattedDocument.js";

const cases = [
  ["项目符号", "I", "bullet", ["●", "●"], "圆点"],
  ["编号列表", "U", "ordered", ["1.", "2."], "数字编号"],
  ["待办事项", "Y", "todo", [], "待办"],
] as const;
const trigger = (page: Page) => page.locator(".statusbar__stat-trigger");
const card = (page: Page) => page.getByRole("dialog", { name: "字数统计详情" });

async function details(page: Page, counts: string[], capture?: string) {
  await trigger(page).click();
  await expect(card(page).locator("dd")).toHaveText(counts);
  if (capture)
    await test.info().attach(capture + ".png", {
      body: await page.screenshot({ animations: "disabled" }),
      contentType: "image/png",
    });
  await page.keyboard.press("Escape");
  await expect(card(page)).toBeHidden();
}

for (const path of ["专业栏", "主快捷键", "备用快捷键"] as const) {
  test(
    path + "跨两段切换圆点、编号和待办，保留正文和反向选区",
    async ({ doc, page }) => {
      await expect(trigger(page)).toHaveText("4/12 个字");
      for (const [label, key, kind, marks, name] of cases) {
        const tool = doc.tool(label);
        await expect(tool).toHaveAttribute(
          "aria-keyshortcuts",
          new RegExp(
            "(Meta|Control)\\+Shift\\+" + key + " Alt\\+Shift\\+" + key,
          ),
        );
        const ps =
          path === "专业栏"
            ? await doc.click(label)
            : await doc.press(
                path === "主快捷键"
                  ? "ControlOrMeta+Shift+" + key.toLowerCase()
                  : "Alt+Shift+Key" + key,
              );
        await doc.selected();
        await expect(tool).toHaveAttribute("aria-pressed", "true");
        await expect(page.locator(".block-row__list-marker")).toHaveText([
          ...marks,
        ]);
        await expect(page.locator(".block-row__todo-check")).toHaveCount(
          kind === "todo" ? 2 : 0,
        );
        expect(ps.map((p) => p.list?.kind ?? null)).toEqual(
          Array(2).fill(kind === "todo" ? null : kind),
        );
        await expect(trigger(page)).toHaveText("5/14 个字");
        const counts = [
          "5/14",
          "5/14",
          ...(kind === "ordered" ? ["7/18", "6/16"] : ["6/16", "5/14"]),
        ];
        if (path === "专业栏") {
          await details(page, counts, kind);
          await doc.selected();
          paired(
            label,
            "跨段四字改为" +
              name +
              "，全文 " +
              (kind === "ordered" ? "14 字 18 字符" : "14 字 16 字符") +
              "，重选后含下一行标记共 5 字",
          );
        }
      }
      await doc.press("ControlOrMeta+z");
      await expect(page.locator(".block-row__list-marker")).toHaveText([
        "1.",
        "2.",
      ]);
      await doc.press("ControlOrMeta+Shift+z");
      await expect(page.locator(".block-row__todo-check")).toHaveCount(2);
      await doc.span();
      await doc.click("待办事项");
      await expect(trigger(page)).toHaveText("4/12 个字");
      await expect(page.locator(".block-row__todo-check")).toHaveCount(0);
    },
  );
}

test("编号段首、段内、全选和取消编号分别统计，切换统计口径保留选择", async ({
  doc,
  page,
}) => {
  await doc.click("编号列表");
  await select(doc.bodies.nth(2), 0, 2);
  await details(page, ["3/14", "3/14", "5/18", "4/16"]);
  await select(doc.bodies.nth(2), 1, 3);
  await details(page, ["2/14", "2/14", "2/18", "2/16"]);
  await doc.span();
  await doc.click("编号列表");
  await expect(trigger(page)).toHaveText("4/12 个字");
  await page.keyboard.press("ControlOrMeta+a");
  await expect(trigger(page)).toHaveText("12/12 个字");
  await doc.tool("编号列表").click();
  await expect(page.locator(".block-row__list-marker")).toHaveText([
    "1.",
    "2.",
    "3.",
  ]);
  await details(page, ["15/15", "15/15", "21/21", "18/18"], "whole-list");
  await expect(trigger(page)).toHaveText("15/15 个字");
  await doc.tool("编号列表").click();
  await expect(trigger(page)).toHaveText("12/12 个字");
  await doc.bodies.first().click();
  await doc.span();
  await trigger(page).click();
  await card(page)
    .getByRole("button", { name: "字符数（计空格）", exact: true })
    .click();
  await expect(trigger(page)).toHaveText("4/12 个字符");
  await doc.selected();
});

test("待办勾选、重载和取消勾选不改变标记字数，标题和段落设置不触发列表", async ({
  doc,
  page,
}) => {
  await page.getByRole("textbox", { name: "文档标题" }).focus();
  await page.keyboard.press("Alt+Shift+KeyI");
  await doc.span();
  await doc.dialog();
  await doc.field("左侧").focus();
  await page.keyboard.press("Alt+Shift+KeyY");
  await doc.cancel();
  expect(await doc.read()).toEqual(doc.original);
  await doc.span();
  await doc.click("待办事项");
  const check = page.locator(".block-row__todo-check").first();
  await doc.commit(() => check.click());
  await expect(check).toBeChecked();
  await page.reload();
  await expect(check).toBeChecked();
  await expect(trigger(page)).toHaveText("14 个字");
  await details(page, ["14", "14", "16", "14"], "checked");
  await doc.commit(() => check.click());
  await expect(check).not.toBeChecked();
  await doc.span();
  await details(page, ["5/14", "5/14", "6/16", "5/14"]);
});

test("十段编号的第一项取消后，未编辑的第十项从两位变成一位，撤销和重载一致", async ({
  doc,
  request,
  page,
}) => {
  const template = doc.original.model.blocks[0]!;
  await seed(
    request,
    doc.id,
    Array.from({ length: 7 }, (_, i) => ({
      type: "insertBlock" as const,
      index: i + 3,
      block: { ...template, id: "numbered" + i },
    })),
  );
  await page.reload();
  await expect(doc.bodies).toHaveCount(10);
  await doc.bodies.first().click();
  await page.keyboard.press("ControlOrMeta+a");
  await doc.tool("编号列表").click();
  const last = page.locator(".block-row__list-marker").last();
  await expect(last).toHaveText("10.");
  await details(page, ["50/50", "50/50", "71/71", "61/61"]);
  await doc.bodies.first().click();
  await page.keyboard.press("Alt+Shift+KeyU");
  await expect(last).toHaveText("9.");
  await details(page, ["49", "49", "67", "58"]);
  await doc.tool("撤销").click();
  await expect(last).toHaveText("10.");
  await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
  await page.reload();
  await expect(last).toHaveText("10.");
  await details(page, ["50", "50", "71", "61"]);
});

test("修订模式下列表快捷键不能绕过审阅直接写入", async ({ doc, page }) => {
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await page.getByRole("button", { name: "修订模式", exact: true }).click();
  await expect(doc.bodies.first()).not.toBeEditable();
  await doc.bodies.first().click();
  await expect(
    page.getByRole("textbox", { name: "直接输入修订" }),
  ).toBeFocused();
  for (const [, key] of cases) {
    await page.keyboard.press("ControlOrMeta+Shift+" + key.toLowerCase());
    await page.keyboard.press("Alt+Shift+Key" + key);
  }
  await expect(
    page.locator(".block-row__list-marker, .block-row__todo-check"),
  ).toHaveCount(0);
  await expect(trigger(page)).toHaveText("12 个字");
  expect(await doc.read()).toEqual(doc.original);
});
