import { expect, test, type Page } from "@playwright/test";
import { setup } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { createDocumentFixture, deleteFixture } from "../support/fixtures.js";

const mark = (name: string) => checkedControl("文档", "快捷插入", name);
async function choose(page: Page, name: string, child?: string) {
  await page.getByRole("button", { name: "插入菜单", exact: true }).click();
  const menu = page.getByRole("menu", { name: "快捷插入菜单" });
  await menu.getByRole("menuitem", { name, exact: true }).click();
  if (child) {
    const area = "快捷插入 · " + name;
    const sub = page.getByRole("menu", { name: area });
    await sub.getByRole("menuitem", { name: child, exact: true }).click();
    await expect(sub).toBeHidden();
  }
  await expect(menu).toBeHidden();
}

const groups = {
  形状: {
    矩形说明框: "rect",
    圆角胶囊框: "rounded",
    菱形决策节点: "diamond",
    三阶段水平流程图: "flow",
  },
  控件: {
    格式文本控件: "prompt",
    下拉列表控件: "status",
    日期选择器控件: "date",
  },
  内容块: Object.fromEntries(
    [
      "会议纪要",
      "工作日报",
      "项目里程碑",
      "任务清单",
      "工作计划",
      "个人简历",
    ].map((t) => [t, t]),
  ),
  文本框: { 横排文本框: "horizontal", 竖排文本框: "vertical", 插入高亮文本框: "callout", 插入艺术字标题: "艺术字主标题" },
  尾注脚注: { 插入脚注: "footnotes", 插入尾注: "endnotes" },
};
for (const [name, items] of Object.entries(groups)) {
  test("快捷插入子菜单与撤销 · " + name, async ({ page, request }) => {
    const doc = await setup(page, request);
    try {
      const before = await doc.read();
      for (const [child, value] of Object.entries(items)) {
        await doc.body.click();
        const { model } = await doc.transact(() => choose(page, name, child));
        const second = model.blocks.find((block) => block.id === model.root[1]);
        if (name === "形状" || name === "控件") {
          const shape = name === "形状";
          expect(second?.data).toMatchObject({
            type: "extension",
            data: {
              typeId: shape ? "oo.shape" : "oo.control",
              raw: { [shape ? "shapeKind" : "controlKind"]: value },
            },
          });
        } else if (name === "尾注脚注") {
          const notes =
            value === "footnotes"
              ? model.pageSemantics.footnotes
              : model.pageSemantics.endnotes;
          expect(notes).toMatchObject([{ anchor: { blockId: model.root[0] } }]);
        } else if(value==="horizontal"||value==="vertical"){
          expect(second?.data).toMatchObject({type:"extension",data:{typeId:"oo.shape",raw:{textBox:true,vertical:value==="vertical",shapeKind:"rectangle"}}});
        } else if (value === "callout")
          expect(second?.kind.type).toBe("callout");
        else {
          expect(second?.content?.text).toContain(value);
          if (name === "内容块") {
            expect(model.root.length).toBeGreaterThan(2);
            expect(second?.kind.type).toBe("heading");
          }
        }
        expect(
          (await doc.transact(() => doc.button("撤销").click())).model,
        ).toEqual(before.model);
        checkedControl("文档", "快捷插入 · " + name, child);
      }
      mark(name);
    } finally {
      await doc.remove();
    }
  });
}
for (const name of [
  "书签",
  "题注",
  "页眉页脚",
  "页码",
  "批注",
  "符号",
  "会议链接",
  "第三方内容",
  "在线文档",
  "云文件",
]) {
  test("开始菜单 · " + name, async ({ page, request }) => {
    const doc = await setup(page, request);
    try {
      const before = await doc.read();
      if (name === "在线文档" || name === "云文件") {
        const title = "样例-" + crypto.randomUUID().slice(0, 12);
        const target = await createDocumentFixture(request, title);
        try {
          await choose(page, name);
          const dialog = page.getByRole("dialog", { name: "插入" + name });
          const search = dialog.getByLabel("搜索" + name);
          await search.fill("检索");
          await page.keyboard.press("Escape");
          await expect(search).toHaveValue("");
          await search.fill(title);
          const link = name === "在线文档";
          if (link)
            await dialog
              .getByRole("radio", { name: title, exact: true })
              .check();
          else {
            await dialog
              .getByRole("group", { name: "来源文件" })
              .getByRole("button")
              .filter({ hasText: title })
              .click();
            await dialog.getByRole("checkbox", { name: /当前版本/ }).check();
          }
          const { model } = await doc.transact(() =>
            dialog
              .getByRole("button", {
                name: link ? "插入" : "插入副本",
                exact: true,
              })
              .click(),
          );
          await expect(dialog).toBeHidden();
          const item = model.blocks.find((b) => b.id === model.root[1]);
          expect(item?.data).toMatchObject(
            link
              ? {
                  type: "link",
                  data: {
                    url: new URL(
                      "/?doc=" + target.artifactId + "&shared=1",
                      page.url(),
                    ).href,
                  },
                }
              : { type: "attachment", data: { fileName: title + ".docx" } },
          );
          expect(
            (await doc.transact(() => doc.button("撤销").click())).model,
          ).toEqual(before.model);
        } finally {
          await deleteFixture(request, target);
        }
      } else {
        await choose(page, name);
        if (name === "批注") {
          const panel = page.getByRole("complementary", { name: "文档审阅" });
          await panel
            .getByPlaceholder("评论内容，可使用 @用户ID")
            .fill("快捷批注示例");
          await panel
            .getByRole("button", { name: "添加评论", exact: true })
            .click();
          await expect(
            panel.getByText("快捷批注示例", { exact: true }),
          ).toBeVisible();
          expect(await doc.read()).toEqual(before);
        } else if (name === "书签" || name === "题注") {
          const panel = page.getByRole("complementary", { name: "书签与引用" });
          await panel
            .getByLabel(name === "书签" ? "书签名称" : "题注说明", {
              exact: true,
            })
            .fill("测试段落");
          const { model } = await doc.transact(() =>
            panel
              .getByRole("button", {
                name: name === "书签" ? "添加书签" : "插入题注",
                exact: true,
              })
              .click(),
          );
          expect(
            name === "书签"
              ? model.references.bookmarks
              : model.references.captions,
          ).toHaveLength(1);
        } else if (name === "页眉页脚" || name === "页码") {
          const panel = page.getByRole("complementary", {
            name: "页眉页脚与注释",
          });
          if (name === "页码") {
            await panel.getByLabel("在页脚显示页码").check();
            await panel.getByLabel("起始页码").fill("8");
          } else await panel.getByLabel("页眉内容").fill("方案说明");
          const { model } = await doc.transact(() =>
            panel.getByRole("button", { name: "应用到当前节" }).click(),
          );
          const section = model.pageSemantics.sections[0];
          if (name === "页码") expect(section?.pageNumbering?.startAt).toBe(8);
          else
            await expect(page.locator(".block-editor__header")).toContainText(
              "方案说明",
            );
        } else if (name === "符号") {
          const content = await doc.commit(() =>
            page.getByRole("button", { name: "Ω", exact: true }).click(),
          );
          expect(content.text).toBe("前Ω后");
        } else {
          const dialog = page.getByRole("dialog");
          const url = "https://example.org/sample";
          await dialog.getByLabel("链接地址").fill(url);
          const { model } = await doc.transact(() =>
            dialog.getByRole("button", { name: "确定" }).click(),
          );
          expect(
            model.blocks.some(
              (block) =>
                block.data.type === "link" && block.data.data.url === url,
            ),
          ).toBe(true);
          expect(
            (await doc.transact(() => doc.button("撤销").click())).model,
          ).toEqual(before.model);
        }
      }
      mark(name);
    } finally {
      await doc.remove();
    }
  });
}
test("快捷插入在桌面和手机宽度下可以展开和关闭", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    for (const width of [1440, 390]) {
      await page.setViewportSize({ width, height: 850 });
      await doc.button("插入菜单").click();
      const menu = page.getByRole("menu", { name: "快捷插入菜单" });
      await expect(menu).toBeVisible();
      await expect(menu.getByRole("menuitem")).toHaveCount(32);
      await menu.getByRole("menuitem", { name: "形状", exact: true }).click();
      const sub = page.getByRole("menu", { name: "快捷插入 · 形状" });
      await expect(
        sub.getByRole("menuitem", { name: "直线", exact: true }),
      ).toBeInViewport({ ratio: 0.98 });
      await info.attach(
        width === 390 ? "quick-phone.png" : "quick-insert.png",
        {
          body: await page.screenshot({ animations: "disabled" }),
          contentType: "image/png",
        },
      );
      await page.keyboard.press("Escape");
      await expect(sub).toBeHidden();
      if (await menu.isVisible()) await page.keyboard.press("Escape");
      await expect(menu).toBeHidden();
    }
  } finally {
    await doc.remove();
  }
});
