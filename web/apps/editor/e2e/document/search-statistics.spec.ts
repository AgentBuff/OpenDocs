import {
  expect,
  test as base,
  type Page,
  type Locator,
} from "@playwright/test";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
  readArtifactRevision,
  readDocumentText,
} from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { seedTable } from "./table-fixture.js";

// Recorded manually in a separate Tencent blank document on 2026-12-27.
// Never log in to, create or edit an external document in this test.
const original = "中文，Ab ab AB。\n测试 Abc 123!";
const afterOne = "中文，Ab ab 新词。\n测试 Abc 123!";
const afterAll = "中文，新词 新词 新词。\n测试 新词c 123!";
const area = "查找和替换";
const metrics = "状态栏 · 字数统计";
const button = (root: Page | Locator, name: string) =>
  root.getByRole("button", { name, exact: true });
const count = (page: Page) =>
  button(page.locator("footer.editor__statusbar"), "字数统计");
const dialog = (page: Page, title: string) =>
  page.getByRole("dialog", { name: title, exact: true });
const find = (page: Page) => page.getByRole("region", { name: area });
const field = (page: Page) => find(page).getByRole("searchbox");
const result = (page: Page) => find(page).locator("output");
const openSearch = async (page: Page, query: string) => {
  await page.keyboard.press("ControlOrMeta+f");
  await expect(field(page)).toBeFocused();
  await field(page).fill(query);
};
const check = (...labels: string[]) =>
  labels.forEach((label) => checkedControl("文档", area, label));
function compare(area: string, labels: string[], observed: string) {
  for (const label of labels) {
    checkedControl("文档", area, label);
    base.info().annotations.push({
      type: "toolbar-tencent-sample",
      description: JSON.stringify(["文档", area, label, observed]),
    });
  }
}
const test = base.extend<{ id: string }>({
  id: async ({ request }, use) => {
    const file = await createDocumentFixture(request, "字数统计和查找");
    try {
      await use(file.artifactId);
    } finally {
      await deleteFixture(request, file);
    }
  },
});
async function seed(page: Page, id: string, text = original) {
  await openDocument(page, id);
  const paragraphs = page.locator(".block-row__content");
  for (const [i, line] of text.split("\n").entries()) {
    if (i) {
      await paragraphs.nth(i - 1).press("End");
      await paragraphs.nth(i - 1).press("Enter");
    }
    await paragraphs.nth(i).fill(line);
  }
  await expect.poll(() => readDocumentText(page.request, id)).toContain(text);
}
async function attach(name: string, locator: Locator) {
  await base.info().attach(name + ".png", {
    body: await locator.screenshot(),
    contentType: "image/png",
  });
}
test("两段混排同样本 · 反向回绕、第三处替换、取消确认、整批撤销", async ({
  page,
  id,
  request,
}) => {
  await seed(page, id);
  const before = await readArtifactRevision(request, id);
  await expect(count(page)).toHaveText("11 个字");
  await openSearch(page, "Ab");
  const panel = find(page);
  const replacement = panel.getByLabel("替换内容", { exact: true });
  await expect(replacement).toBeHidden();
  await expect(result(page)).toHaveText("1/4");
  await field(page).press("Shift+Enter");
  await expect(result(page)).toHaveText("4/4");
  await field(page).press("Shift+Enter");
  await expect(result(page)).toHaveText("3/4");
  await button(panel, "展开替换").click();
  await expect(result(page)).toHaveText("3/4");
  await replacement.fill("新词");
  await attach("find-replace", panel);
  await button(panel, "替换").click();
  await expect(result(page)).toHaveText("3/3");
  await expect.poll(() => page.evaluate(() => String(window.getSelection()))).toBe("Ab");
  await expect(count(page)).toHaveText("1/12 个字");
  await expect.poll(() => readDocumentText(request, id)).toBe(afterOne);
  expect(await readArtifactRevision(request, id)).toBe(before + 1);
  const confirm = dialog(page, "确认全部替换");
  await button(panel, "全部替换").click();
  await expect(confirm).toContainText(
    "确定将此文档内的3处“Ab”全部替换为“新词”吗？",
  );
  await attach("confirm", confirm);
  await button(confirm, "取消").click();
  await expect(confirm).toBeHidden();
  expect(await readDocumentText(request, id)).toBe(afterOne);
  expect(await readArtifactRevision(request, id)).toBe(before + 1);
  await button(panel, "全部替换").click();
  await button(confirm, "确定").click();
  const done = dialog(page, "替换结果");
  await expect(done).toContainText("共完成3处结果替换。");
  await button(done, "确定").click();
  await expect(result(page)).toHaveText("无结果");
  for (const name of ["替换", "全部替换"]) {
    await expect(button(panel, name)).toBeDisabled();
    checkedGuard("文档", area, name);
  }
  await expect.poll(() => readDocumentText(request, id)).toBe(afterAll);
  expect(await readArtifactRevision(request, id)).toBe(before + 2);
  await expect(count(page)).toHaveText("16 个字");
  await button(panel, "关闭查找").click();
  await count(page).click();
  const card = dialog(page, "字数统计详情");
  await expect(card.locator("dd")).toHaveText(["16", "14", "23", "19"]);
  await attach("word-count", card);
  await page.keyboard.press("Escape");
  const undo = button(page.locator(".doc-ribbon__card"), "撤销");
  for (const [text, words] of [
    [afterOne, 12],
    [original, 11],
  ] as const) {
    await undo.click();
    await expect.poll(() => readDocumentText(request, id)).toBe(text);
    await expect(count(page)).toHaveText(words + " 个字");
  }
  compare(
    area,
    ["查找内容", "展开替换"],
    "同样本 · Ab 命中 4 处，Shift+Enter 回绕，展开保留 3/4",
  );
  compare(area, ["替换内容", "替换"], "同样本 · 第三处换成新词，3/3，12 个字");
  compare(
    area,
    ["全部替换"],
    "同样本 · 确认 3 处，取消无改动，完成后无结果，撤销恢复 12 字",
  );
  check("关闭查找");
});
test("底栏四种统计切换与重开不增加版本", async ({ page, id, request }) => {
  await seed(page, id);
  const before = await readArtifactRevision(request, id);
  const card = dialog(page, "字数统计详情");
  const labels = [
    "字符数（计空格）",
    "字符数（不计空格）",
    "字数（不计标点）",
    "字数",
  ];
  const expected = [
    "23 个字符",
    "19 个字符 (不计空格)",
    "9 个字 (不计标点)",
    "11 个字",
  ];
  for (const [i, label] of labels.entries()) {
    await count(page).click();
    await expect(card.locator("dd")).toHaveText(["11", "9", "23", "19"]);
    await expect(button(card, labels[(i + 3) % 4])).toHaveAttribute(
      "aria-pressed",
      "true",
    );
    await button(card, label).click();
    await expect(card).toBeHidden();
    await expect(count(page)).toHaveText(expected[i]);
    if (i === 1) {
      await page.reload();
      await expect(count(page)).toHaveText(expected[i]);
    }
  }
  expect(await readArtifactRevision(request, id)).toBe(before);
  compare(metrics, labels, "同样本 · 混排统计 11、9、23、19，可切换底栏单位");
  compare(
    "状态栏",
    ["字数统计"],
    "同样本 · 两段混排 11 个字，点击展开四项统计",
  );
});
test("空白文档 · 关闭清空查询，切换查找保留原词，零结果禁用替换", async ({
  page,
  id,
  request,
}) => {
  await openDocument(page, id);
  const before = await readArtifactRevision(request, id);
  await count(page).click();
  await expect(dialog(page, "字数统计详情").locator("dd")).toHaveText([
    "0",
    "0",
    "0",
    "0",
  ]);
  await page.keyboard.press("Escape");
  await page.setViewportSize({ width: 390, height: 780 });
  await openSearch(page, "Ab查找49");
  await expect(result(page)).toHaveText("无结果");
  await button(find(page), "展开替换").click();
  for (const name of ["上一个匹配", "下一个匹配", "替换", "全部替换"])
    await expect(button(find(page), name)).toBeDisabled();
  await attach("find-mobile", find(page));
  expect(
    await find(page).evaluate(
      (el) =>
        el.scrollWidth <= el.clientWidth &&
        el.getBoundingClientRect().right <= innerWidth,
    ),
  ).toBe(true);
  await button(find(page), "返回查找").click();
  await expect(field(page)).toBeFocused();
  await expect(field(page)).toHaveValue("Ab查找49");
  await field(page).press("Escape");
  await expect(find(page)).toBeHidden();
  await page.keyboard.press("ControlOrMeta+f");
  await expect(field(page)).toHaveValue("");
  await button(find(page), "展开替换").click();
  await find(page).getByLabel("替换内容", { exact: true }).press("Escape");
  await expect(find(page)).toBeHidden();
  expect(await readArtifactRevision(request, id)).toBe(before);
  compare(
    area,
    ["返回查找"],
    "同样本 · 空白页 Ab查找49 无结果，返回保留原词，Esc 后重开清空",
  );
});
test("键入与粘贴后首次回车定位第一项，再连续前进并回绕", async ({
  page,
  id,
}) => {
  await seed(page, id);
  for (const method of ["typing", "paste"]) {
    await page.keyboard.press("ControlOrMeta+f");
    const input = field(page);
    await expect(input).toBeFocused();
    if (method === "typing") await input.pressSequentially("Ab");
    else {
      await page
        .context()
        .grantPermissions(["clipboard-read", "clipboard-write"]);
      await page.evaluate(() => navigator.clipboard.writeText("Ab"));
      await input.press("ControlOrMeta+v");
      await expect(input).toHaveValue("Ab");
    }
    await expect(result(page)).toHaveText("1/4");
    for (const index of [1, 2, 3, 4, 1]) {
      await input.press("Enter");
      await expect(result(page)).toHaveText(index + "/4");
      await expect(input).toBeFocused();
    }
    await input.fill("A");
    await input.press("Shift+Enter");
    await expect(result(page)).toHaveText("4/4");
    await input.press("Enter");
    await expect(result(page)).toHaveText("1/4");
    await input.press("Escape");
  }
});

test("区分大小写与全字组合，前后匹配跨段移动", async ({ page, id }) => {
  await seed(page, id);
  await openSearch(page, "Ab");
  await expect(result(page)).toHaveText("1/4");
  await button(find(page), "上一个匹配").click();
  await expect(result(page)).toHaveText("4/4");
  await button(find(page), "下一个匹配").click();
  await expect(result(page)).toHaveText("1/4");
  await find(page).getByLabel("区分大小写").check();
  await expect(result(page)).toHaveText("1/2");
  await find(page).getByLabel("全字匹配").check();
  await expect(result(page)).toHaveText("1/1");
  await find(page).getByLabel("区分大小写").uncheck();
  await expect(result(page)).toHaveText("1/3");
  await page.keyboard.press("ControlOrMeta+f");
  await expect(field(page)).toBeFocused();
  await expect(field(page)).toHaveValue("Ab");
  check("上一个匹配", "下一个匹配", "区分大小写", "全字匹配");
});
test("确认期间另一窗口同数量改词，禁止按旧版本替换", async ({
  page,
  id,
  request,
  browser,
  baseURL,
}) => {
  await seed(page, id, "Ab 左");
  const other = await browser.newPage({ baseURL });
  try {
    await openDocument(other, id);
    await openSearch(page, "Ab");
    await button(find(page), "展开替换").click();
    await find(page).getByLabel("替换内容", { exact: true }).fill("新词");
    await button(find(page), "全部替换").click();
    const confirm = dialog(page, "确认全部替换");
    await expect(button(confirm, "确定")).toBeEnabled();
    await other.locator(".block-row__content").first().fill("右 Ab");
    await expect.poll(() => readDocumentText(request, id)).toBe("右 Ab");
    await expect(button(confirm, "确定")).toBeDisabled({ timeout: 25000 });
    await expect(confirm).toContainText("文档或权限已变化");
    await page.keyboard.press("Escape");
    await expect(confirm).toBeHidden();
    await expect(result(page)).toHaveText("1/1");
    expect(await readDocumentText(request, id)).toBe("右 Ab");
  } finally {
    await other.close();
  }
});
test("正文与四格表连续查找，批量删除匹配并撤销，表格计数跟随修改", async ({
  page,
  id,
  request,
}) => {
  await seedTable(request, id, () => ({ text: "Ab中", runs: [] }));
  await seed(page, id, "Ab");
  await expect(count(page)).toHaveText("9 个字");
  await openSearch(page, "Ab");
  await expect(result(page)).toHaveText("1/5");
  await button(find(page), "下一个匹配").click();
  await expect(result(page)).toHaveText("2/5");
  await expect
    .poll(() =>
      page.evaluate(
        () =>
          window.getSelection()?.anchorNode?.parentElement?.closest("td")
            ?.cellIndex,
      ),
    )
    .toBe(0);
  await button(find(page), "展开替换").click();
  await button(find(page), "全部替换").click();
  await button(dialog(page, "确认全部替换"), "确定").click();
  await button(dialog(page, "替换结果"), "确定").click();
  const cells = page.locator('[data-block-id="table"] td');
  await expect(cells).toHaveText(["中", "中", "中", "中"]);
  await expect(count(page)).toHaveText("4 个字");
  await button(find(page), "关闭查找").click();
  await button(page.locator(".doc-ribbon__card"), "撤销").click();
  await expect(cells).toHaveText(["Ab中", "Ab中", "Ab中", "Ab中"]);
  await expect(count(page)).toHaveText("9 个字");
});
