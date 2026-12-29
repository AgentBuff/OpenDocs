import {
  test as base,
  expect,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import { seed, snapshot } from "../support/documentCommands.js";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
} from "../support/fixtures.js";
import { paired } from "../support/threeParagraphs.js";

// Four real paragraphs, pasted as plain text in the Tencent comparison file.
// Only the bullet word totals (plus the hollow-circle details) were read there.
// Recalculate after every local change instead of retaining stale numerators.
const lines = ["项目概览", "本期工作", "交付清单", "下期计划"];
type Totals = readonly [number, number, number, number];
const none = [16, 16, 16, 16] as const;
const simple = [20, 20, 28, 24] as const;
const nested = [20, 20, 34, 30] as const;
const chinese = [24, 20, 28, 24] as const;
const chapters = [28, 28, 32, 28] as const;
const bullets = [20, 20, 24, 20] as const;
const single = [
  ["中文数字加顿号", "一、 二、 三、 四、", chinese],
  ["括号中文数字", "（一） （二） （三） （四）", [28, 20, 32, 28]],
  ["数字加顿号", "1、 2、 3、 4、", chinese],
  ["数字加右括号", "1) 2) 3) 4)", simple],
  ["括号数字", "(1) (2) (3) (4)", [20, 20, 32, 28]],
  ["大写字母", "A. B. C. D.", simple],
  ["小写字母", "a. b. c. d.", simple],
  ["带圈数字", "① ② ③ ④", bullets],
  ["无编号", "", none],
] as const;

async function setup(page: Page, request: APIRequestContext, id: string) {
  const { read } = snapshot(request, id);
  const first = (await read()).model.blocks[0]!;
  await seed(request, id, [
    {
      type: "replaceBlockText",
      blockId: first.id,
      content: { text: lines[0]!, runs: [] },
    },
    ...lines
      .slice(1)
      .map((text, i) => ({
        type: "insertBlock" as const,
        index: i + 1,
        block: { ...first, id: "part" + i, content: { text, runs: [] } },
      })),
  ]);
  await openDocument(page, id);
  const bodies = page.locator(".block-row__content");
  const markers = page.locator(".block-row__list-marker");
  const counter = page.locator(".statusbar__stat-trigger");
  const tool = (name: string) =>
    page
      .getByRole("tabpanel", { name: "开始", exact: true })
      .getByRole("button", { name, exact: true });
  const all = async () => {
    await bodies.first().click();
    await page.keyboard.press("ControlOrMeta+a");
    await expect(counter).toHaveText(/^(\d+)\/\1 个字$/);
  };
  async function commit(action: () => Promise<unknown>) {
    const before = await read();
    await action();
    await expect
      .poll(async () => (await read()).revision)
      .toBe(before.revision + 1);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    const result = (await read()).model;
    expect(result.blocks.map((b) => b.content?.text)).toEqual(lines);
    await expect(bodies).toHaveText(lines);
    return result;
  }
  async function choose(name: string, bullet = false, keep = false) {
    const group = bullet ? "项目符号" : "数字编号";
    await tool(group + "更多选项").click();
    const menu = page.getByRole("menu", { name: group + "库", exact: true });
    if (keep) await expect(menu).toContainText("按住 Shift 选择可保留层级");
    await menu
      .getByRole("menuitemradio", { name, exact: true })
      .click({ modifiers: keep ? ["Shift"] : [] });
    await expect(menu).toBeHidden();
  }
  async function check(totals: Totals, labels: string, pic?: string) {
    await expect(markers).toHaveText(labels ? labels.split(" ") : []);
    await expect(counter).toHaveText(totals[0] + "/" + totals[0] + " 个字");
    await counter.click();
    const card = page.getByRole("dialog", { name: "字数统计详情" });
    await expect(card.locator("dd")).toHaveText(totals.map((n) => n + "/" + n));
    if (pic)
      await base
        .info()
        .attach(pic + ".png", {
          body: await page.screenshot({ animations: "disabled" }),
          contentType: "image/png",
        });
    await page.keyboard.press("Escape");
    await expect(card).toBeHidden();
    await expect(counter).toHaveText(totals[0] + "/" + totals[0] + " 个字");
  }
  async function apply(
    name: string,
    labels: string,
    totals: Totals,
    bullet = false,
    pic?: string,
  ) {
    const model = await commit(() => choose(name, bullet));
    await check(totals, labels, pic);
    const local = totals.join("、");
    const wordOnly = bullet && name !== "空心圆分级" && name !== "无项目符号";
    const summary =
      name + "，本地全文 " + local + "，腾讯全文 " + (wordOnly ? "20 字" : local);
    paired(name, summary, "开始 · " + (bullet ? "项目符号库" : "数字编号库"));
    return model;
  }
  await all();
  return { bodies, markers, tool, all, read, commit, choose, check, apply };
}
const test = base.extend<{ doc: Awaited<ReturnType<typeof setup>> }>({
  doc: async ({ page, request }, use) => {
    const f = await createDocumentFixture(request, "列表样式对照");
    try {
      await use(await setup(page, request, f.artifactId));
    } finally {
      await deleteFixture(request, f);
    }
  },
});

test("单级编号九个位置，四行正文依次切换并移除", async ({ doc }) => {
  for (const [name, labels, totals] of single)
    await doc.apply(
      name,
      labels,
      totals,
      false,
      name === "带圈数字" ? "circled" : undefined,
    );
  paired(
    "数字编号更多选项",
    "四段正文核对九个单级位置和十二个多级位置，包括两处无",
  );
});

test("项目符号九个位置，全文字数随应用和取消改变", async ({ doc }) => {
  for (const [name, glyph] of [
    ["圆点分级", "●"],
    ["方块分级", "■"],
    ["菱形分级", "◆"],
    ["空心圆分级", "○"],
    ["箭头分级", "➢"],
    ["对勾分级", "✓"],
    ["花菱分级", "❖"],
    ["圆方菱分级", "●"],
  ] as const)
    await doc.apply(
      name,
      Array(4).fill(glyph).join(" "),
      bullets,
      true,
      name === "空心圆分级" ? "hollow" : undefined,
    );
  await doc.apply("无项目符号", "", none, true);
  paired(
    "项目符号更多选项",
    "八种分级项目符号逐个套用于四段，全文 20 字，选无后回到 16 字",
  );
});

const decimal = "1. 1.1. 1.1.1. 2.";
async function indent(doc: Awaited<ReturnType<typeof setup>>) {
  for (const index of [1, 2, 2]) {
    await doc.bodies.nth(index).click();
    await doc.commit(() => doc.tool("增加缩进").click());
  }
  await doc.all();
  await doc.check(nested, decimal, "indented");
}
test("十二个多级位置，逐级数字改为平齐保留层级，换格式从首级开始", async ({
  doc,
}) => {
  await doc.apply("逐级数字", "1. 2. 3. 4.", simple);
  await indent(doc);
  const positions = () =>
    doc.markers.evaluateAll((items) =>
      items.map((item) => item.getBoundingClientRect().left),
    );
  const [a, b, c, d] = await positions();
  expect(b - a).toBeCloseTo(440 / 15, 1);
  expect(c - a).toBeCloseTo(880 / 15, 1);
  expect(d).toBeCloseTo(a, 1);
  const before = await doc.read();
  await doc.choose("逐级数字");
  await doc.check(nested, decimal);
  expect(await doc.read()).toEqual(before);
  await doc.apply("逐级数字平齐", decimal, nested, false, "flush");
  expect(new Set(await positions()).size).toBe(1);
  for (const [name, labels, totals] of [
    ["章与中文序号", "第一章 第二章 第三章 第四章", chapters],
    ["章与逐级数字", "第一章 第二章 第三章 第四章", chapters],
    ["章节条款", "第一章 第二章 第三章 第四章", chapters],
    ["中文数字字母", "一、 二、 三、 四、", chinese],
    ["中文数字括号", "一、 二、 三、 四、", chinese],
    ["括号中文分级", "(一) (二) (三) (四)", [28, 20, 32, 28]],
    ["数字字母罗马分级", "1. 2. 3. 4.", simple],
    ["数字字母罗马平齐", "1. 2. 3. 4.", simple],
    ["括号数字字母罗马", "(1) (2) (3) (4)", [20, 20, 32, 28]],
    ["无多级编号", "", none],
  ] as const) {
    const result = await doc.apply(
      name,
      labels,
      totals,
      false,
      name === "章节条款" ? "chapters" : undefined,
    );
    expect(result.blocks.map((b) => b.presentation.indentStart)).toEqual([
      0, 0, 0, 0,
    ]);
    expect(
      result.blocks.map((b) => b.presentation.list?.level ?? null),
    ).toEqual(Array(4).fill(labels ? 0 : null));
  }
});

test("平齐切换到数字字母罗马分级再换回逐级数字，不恢复旧子级", async ({
  doc,
}) => {
  await doc.commit(() => doc.choose("逐级数字"));
  await indent(doc);
  await doc.commit(() => doc.choose("逐级数字平齐"));
  await doc.check(nested, decimal);
  for (const name of ["数字字母罗马分级", "逐级数字"]) {
    const result = await doc.commit(() => doc.choose(name));
    await doc.check(simple, "1. 2. 3. 4.");
    expect(result.blocks.map((b) => b.presentation.list?.level)).toEqual([
      0, 0, 0, 0,
    ]);
  }
});

test("默认重新编号可撤销，按住 Shift 保留分级，重开后仍为章、节、条", async ({
  doc,
  page,
}) => {
  await doc.commit(() => doc.choose("逐级数字"));
  await indent(doc);
  const nestedModel = (await doc.read()).model;
  await doc.commit(() => doc.choose("章节条款"));
  await doc.check(chapters, "第一章 第二章 第三章 第四章");
  await doc.commit(() => doc.tool("撤销").click());
  expect((await doc.read()).model.blocks).toEqual(nestedModel.blocks);
  await doc.all();
  await doc.commit(() => doc.choose("章节条款", false, true));
  await doc.check(chapters, "第一章 第一节 第一条 第二章", "keep-depth");
  await page.reload();
  await expect(doc.markers).toHaveText([
    "第一章",
    "第一节",
    "第一条",
    "第二章",
  ]);
  await doc.all();
  await doc.commit(() => doc.tool("编号列表").click());
  expect(
    (await doc.read()).model.blocks.map((b) => b.presentation.indentStart),
  ).toEqual([0, 0, 0, 0]);
  await expect(doc.markers).toHaveCount(0);
});
