import { actorHeaders, actorSession, hasTestIdentities } from "../support/officeIdentity.js";
import { mediaPng } from "../support/mediaFixture.js";
import { expect, test } from "@playwright/test";
import type { DocumentModel, SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision, waitForPersistedText } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

test.describe.configure({ mode: "parallel" });

type Case = {
  trigger: string;
  area?: string;
  item?: string;
  verify: (model: DocumentModel) => void;
};
const second = (model: DocumentModel) => model.blocks.find(block => block.id === model.root[1]);
const extension = (typeId: string, raw: object = {}) => (model: DocumentModel) =>
  expect(second(model)).toMatchObject({ kind: { type: "extension", typeId }, data: { type: "extension", data: { typeId, raw } } });
const divider = (model: DocumentModel) => expect(second(model)?.kind.type).toBe("divider");
const cases: Case[] = [
  ...Object.entries({
    "插入新公式（LaTeX）": "\\sqrt{b^2 - 4ac}", 圆的面积: "\\pi r^2", 二项式定理: "\\binom{n}{k}",
    勾股定理: "a^2 + b^2 = c^2", 二次公式: "\\sqrt{b^2 - 4ac}", 傅立叶级数: "\\cos\\frac",
    泰勒展开式: "\\frac{x^3}{3!}", 欧拉恒等式: "e^{i\\pi} + 1 = 0", 三角恒等式: "\\sin^2\\theta",
    定积分公式: "F(b) - F(a)",
  }).map(([item, latex]) => ({
    trigger: "公式", area: "插入公式", item, verify: extension("oo.formula", { latex: expect.stringContaining(latex) }),
  })),
  ...Object.entries({ 引用块: "quote", 高亮块: "callout", 待办事项: "todo" }).map(([item, kind]) => ({
    trigger: "更多插入", area: "更多插入", item, verify: (model: DocumentModel) => expect(second(model)?.kind.type).toBe(kind),
  })),
  ...[false,true].map(vertical => ({trigger:"文本框",area:"插入文本框",item:vertical?"竖排文本框":"横排文本框",verify:extension("oo.shape",{shapeKind:"rectangle",textBox:true,vertical,label:""})})),
  { trigger: "文本框", area: "插入文本框", item: "插入高亮文本框", verify: model => expect(second(model)?.kind.type).toBe("callout") },
  { trigger: "文本框", area: "插入文本框", item: "插入艺术字标题", verify: model => expect(second(model)?.content?.text).toBe("艺术字主标题") },
  { trigger: "符号", verify: model => expect(model.blocks[0].content?.text).toBe("Ω") },
  { trigger: "表格", verify: model => {
    const table = model.blocks.find(block => block.data.type === "table")?.data;
    if (table?.type !== "table") throw new Error("未插入表格");
    expect(table.data.rows).toHaveLength(2);
    expect(table.data.columns).toHaveLength(3);
  } },
  { trigger: "图片", item: "从本地上传图片", verify: model =>
    expect(model.blocks.some(block => block.data.type === "image" && block.data.data.assetId)).toBe(true) },
  { trigger: "本地文件", verify: model =>
    expect(second(model)?.data).toMatchObject({ type: "attachment", data: { fileName: "附录.txt" } }) },
  ...["链接卡片", "嵌入网页", "在线视频"].map(trigger => ({
    trigger, item: trigger === "嵌入网页" ? "自定义网页地址…" : undefined,
    verify: (model: DocumentModel) => expect(model.blocks.some(block =>
      block.data.type === "link" && block.data.data.url === "https://example.org/demo")).toBe(true),
  })),
  { trigger: "代码块", verify: model => expect(second(model)?.kind.type).toBe("code") },
  { trigger: "目录", verify: extension("oo.toc") },
  { trigger: "倒计时", verify: extension("oo.countdown", { targetDate: expect.stringMatching(/^\d{4}-\d\d-\d\d$/) }) },
  { trigger: "电子签名", verify: extension("oo.signature", { strokes: [] }) },
  ...Object.entries({ 矩形说明框: "rect", 圆角胶囊框: "rounded", 菱形决策节点: "diamond", 三阶段水平流程图: "flow" })
    .map(([item, shapeKind]) => ({ trigger: "形状", area: "插入形状", item, verify: extension("oo.shape", { shapeKind }) })),
  ...Object.entries({ 格式文本控件: "prompt", 下拉列表控件: "status", 日期选择器控件: "date" })
    .map(([item, controlKind]) => ({ trigger: "文档控件", area: "文档控件", item, verify: extension("oo.control", { controlKind }) })),
  ...["会议纪要", "工作日报", "项目里程碑", "任务清单", "工作计划", "个人简历"].map(item => ({
    trigger: "内容块模板", area: "内容块模板", item,
    verify: (model: DocumentModel) => {
      expect(model.root.length).toBeGreaterThan(2);
      expect(second(model)?.content?.text).toContain(item);
      expect(second(model)?.kind.type).toBe("heading");
    },
  })),
  { trigger: "分隔符", area: "分隔符", item: "分页符 (⌘↵)", verify: model => expect(second(model)?.presentation.pageBreakBefore).toBe(true) },
  { trigger: "分隔符", area: "分隔符", item: "水平分隔线", verify: divider },
  { trigger: "分隔线", area: "分隔线样式", item: "标准细实线 ──────────", verify: divider },
  ...Object.entries({
    "虚线分隔线 - - - - - -": /^- - -/, "双横线 ══════════": /^═+$/, "波浪装饰线 ～～～～～": /^～+$/,
    "公文红色通栏线": /^━+$/, "公文五角星分隔线 ★": /★/,
  }).map(([item, pattern]) => ({
    trigger: "分隔线", area: "分隔线样式", item,
    verify: (model: DocumentModel) => {
      const block = second(model);
      expect(block?.content?.text).toMatch(pattern);
      expect(block?.presentation.align).toBe("center");
      if (item.startsWith("公文")) expect(block?.content?.runs[0]?.style.color?.toUpperCase()).toBe("#D92027");
    },
  })),
  ...(["脚注", "尾注"] as const).map(kind => ({
    trigger: "脚注", area: "脚注尾注", item: "插入" + kind,
    verify: (model: DocumentModel) => {
      const notes = kind === "脚注" ? model.pageSemantics.footnotes : model.pageSemantics.endnotes;
      expect(notes).toHaveLength(1);
      expect(notes[0].anchor.blockId).toBe(model.root[0]);
      expect(notes[0].content[0].text).toContain(kind);
    },
  })),
];

for (const { trigger, area, item, verify } of cases) {
  test("插入并整次撤销 · " + trigger + (item ? " / " + item : ""), async ({ page, request }) => {
    const fixture = await createDocumentFixture(request, "插入功能核对");
    const read = async () => {
      const response = await request.get("http://127.0.0.1:8788/api/artifacts/" + fixture.artifactId + "/snapshot");
      const { artifact } = await response.json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw new Error("未取得文档快照");
      return { model: artifact.payload.data, revision: artifact.revision };
    };
    try {
      await openDocument(page, fixture.artifactId);
      const before = await read();
      await page.locator(".block-row__content").first().click();
      await page.getByRole("tab", { name: "插入", exact: true }).click();
      const chooser = ["本地文件", "图片"].includes(trigger) ? page.waitForEvent("filechooser") : null;
      await page.getByRole("tabpanel", { name: "插入" }).getByRole("button", { name: trigger, exact: true }).click();
      if (item) await page.getByRole("menuitem", { name: item, exact: true }).click();
      if (chooser) await (await chooser).setFiles(trigger === "图片"
        ? { name: "说明.png", mimeType: "image/png", buffer: mediaPng }
        : { name: "附录.txt", mimeType: "text/plain", buffer: Buffer.from("appendix") });
      if (trigger === "符号") await page.getByRole("button", { name: "Ω", exact: true }).click();
      if (trigger === "表格") await page.getByRole("button", { name: "2 行 3 列", exact: true }).click();
      if (["链接卡片", "嵌入网页", "在线视频"].includes(trigger)) {
        const dialog = page.getByRole("dialog");
        await dialog.getByLabel("链接地址").fill("https://example.org/demo");
        await dialog.getByRole("button", { name: "确定" }).click();
      }
      await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
      verify((await read()).model);
      await page.getByRole("tablist", { name: "专业功能区标签" }).getByRole("tab", { name: "开始" }).click();
      await page.getByRole("button", { name: "撤销", exact: true }).click();
      await expect.poll(read).toEqual({ model: before.model, revision: before.revision + 2 });
      checkedControl("文档", "插入", trigger);
      if (area && item) checkedControl("文档", area, item);
    } finally {
      await deleteFixture(request, fixture);
    }
  });
}

test("在线文档选择、复查权限和跨账号访问不泄露文件名，链接随正文撤销", async ({ page, request, browser }) => {
  const fixture = await createDocumentFixture(request, "入口-" + crypto.randomUUID());
  const title = "项目明细-" + fixture.artifactId;
  const target = await createDocumentFixture(request, title);
  const url = "http://127.0.0.1:8788/api/artifacts/" + fixture.artifactId;
  const snapshot = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
  const dialog = page.getByRole("dialog", { name: "插入在线文档" });
  const open = () => page.getByRole("button", { name: "在线文档", exact: true }).click();
  const save = () => dialog.getByRole("button", { name: "插入", exact: true }).click();
  const choose = async (name: string) => {
    await dialog.getByLabel("搜索在线文档").fill(name);
    await dialog.getByRole("radio", { name, exact: true }).check();
  };
  try {
    await openDocument(page, fixture.artifactId);
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const before = await snapshot();
    for (const label of ["关闭链接设置", "取消"]) {
      await open();
      await dialog.getByRole("button", { name: label, exact: true }).click();
      await expect(dialog).toBeHidden();
      expect(await snapshot()).toEqual(before);
      checkedControl("文档", "插入在线文档", label);
    }
    await open();
    await choose(title);
    await save();
    const href = new URL("/?doc=" + target.artifactId + "&shared=1", page.url()).href;
    const link = page.getByRole("link", { name: "打开链接：" + href, exact: true });
    await expect(link).toHaveAttribute("href", href);
    await expect.poll(snapshot).toMatchObject({ revision: before.revision + 1 });
    const saved = await snapshot();
    expect(saved.payload.data.blocks[1]).toMatchObject({ content: { text: "在线文档" }, data: { type: "link", data: { url: href } } });
    expect(JSON.stringify(saved)).not.toContain(title);
    checkedControl("文档", "插入", "在线文档");
    checkedControl("文档", "插入在线文档", "搜索在线文档");
    checkedControl("文档", "插入在线文档", "插入");
    await page.reload();
    await expect(link).toBeVisible();
    if (hasTestIdentities) {
      const user = "doc-link-reader";
      expect((await request.put(url + "/collaborators/" + user, { data: { role: "viewer" } })).ok()).toBe(true);
      const reader = await browser.newPage(actorSession(actorHeaders(user)));
      try {
        await reader.goto(href);
        await expect(reader.locator(".viewer-error")).toBeVisible();
        await expect(reader.locator("body")).not.toContainText(title);
      } finally {
        await reader.close();
      }
    }
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await page.getByRole("button", { name: "撤销", exact: true }).click();
    await expect.poll(snapshot).toMatchObject({ revision: before.revision + 2, payload: before.payload });
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    const expired = await createDocumentFixture(request, "临时-" + title);
    try {
      await open();
      await choose("临时-" + title);
    } finally {
      await deleteFixture(request, expired);
    }
    await save();
    await expect(dialog.getByRole("alert")).toContainText("无法访问");
    expect((await snapshot()).revision).toBe(before.revision + 2);
    await choose(title);
    await dialog.getByLabel("显示文字").fill("自定义入口");
    await save();
    await expect.poll(async () => (await snapshot()).payload.data.blocks[1]?.content?.text).toBe("自定义入口");
    checkedControl("文档", "插入在线文档", "显示文字");
  } finally {
    await deleteFixture(request, target);
    await deleteFixture(request, fixture);
  }
});

test("插入栏查找和切换工具栏保留正文版本", async ({ page, request }) => {
  const fixture = await createDocumentFixture(request, "工具栏导航");
  try {
    await openDocument(page, fixture.artifactId);
    await page.locator(".block-row__content").first().fill("项目甲、项目乙");
    await waitForPersistedText(request, fixture.artifactId, "项目甲、项目乙");
    const revision = await readArtifactRevision(request, fixture.artifactId);
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    await page.getByRole("button", { name: "查找", exact: true }).click();
    const find = page.getByRole("searchbox", { name: "查找内容" });
    await find.fill("项目");
    await expect(page.locator(".document-find output")).toHaveText("1/2");
    await find.press("Escape");
    await expect(find).toBeHidden();
    checkedControl("文档", "插入", "查找");
    await page.getByRole("button", { name: "工具栏切换" }).click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    await expect(page.getByRole("toolbar", { name: "文档工具栏" })).toBeVisible();
    expect(await readArtifactRevision(request, fixture.artifactId)).toBe(revision);
    checkedControl("文档", "插入", "工具栏切换");
  } finally {
    await deleteFixture(request, fixture);
  }
});
