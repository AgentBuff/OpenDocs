import { actorHeaders, fixtureMember } from "../support/officeIdentity.js";
import { checkHeaderThemes, expectTheme, themeCycle } from "../support/themeChecks.js";
import { test as base, expect, type Page, type APIRequestContext } from "@playwright/test";
import { readFile } from "node:fs/promises";
import {
  createDocumentFixture,
  deleteFixture,
  readDocumentText,
  openDocument,
  readArtifactRevision,
  waitForPersistedText,
} from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const test = base.extend<{ doc: string }>({
  doc: async ({ page, request }, use) => {
    const fixture = await createDocumentFixture(request, "文件回归 " + crypto.randomUUID().slice(0, 8));
    try {
      await openDocument(page, fixture.artifactId);
      await use(fixture.artifactId);
    } finally {
      await deleteFixture(request, fixture);
    }
  },
});
const body = (page: Page) => page.locator(".block-row__content").first();
const top = (page: Page, name: string) => page.locator(".editor__topbar").getByRole("button", { name, exact: true });
const mark = (area: string, ...labels: string[]) => labels.forEach((label) => checkedControl("文档", area, label));
const run = async (page: Page, area: string, name: string) => {
  if (area === "顶栏") return top(page, name).click();
  await page.getByRole("button", { name: "文件菜单", exact: true }).click();
  await page.getByRole("menuitem", { name, exact: true }).click();
};
const menu = (page: Page, name: string) => run(page, "文件菜单", name);
const meta = async (request: APIRequestContext, id: string) => {
  const response = await request.get(api + id);
  expect(response.ok()).toBeTruthy();
  return response.json();
};

test("标题及收藏刷新保留，返回列表前保存输入", async ({ page, request, doc }) => {
  const title = page.getByLabel("文档标题", { exact: true });
  const name = "编辑文件 " + doc.slice(-7);
  const revision = await readArtifactRevision(request, doc);
  await title.fill(name);
  await title.press("Enter");
  await expect.poll(async () => (await meta(request, doc)).title).toBe(name);
  await top(page, "收藏").click();
  await expect.poll(async () => (await meta(request, doc)).starred).toBe(true);
  await page.reload();
  await expect(title).toHaveValue(name);
  await top(page, "取消收藏").click();
  await expect.poll(async () => (await meta(request, doc)).starred).toBe(false);
  expect(await readArtifactRevision(request, doc)).toBe(revision);
  mark("顶栏", "文档标题", "收藏");
  await body(page).fill("返回时保留内容");
  await top(page, "返回文档列表").click();
  await expect(page.locator(".table__body .row--document").filter({ hasText: name })).toBeVisible();
  await waitForPersistedText(request, doc, "返回时保留内容");
  mark("顶栏", "返回文档列表");
});

for (const area of ["顶栏", "文件菜单"]) {
  test(area + "新建空白文档不丢失原文输入", async ({ page, request, doc }) => {
    await body(page).fill("原件刚输入的内容");
    const created = page.waitForResponse((r) => r.url().endsWith("/api/artifacts") && r.request().method() === "POST");
    await run(page, area, "新建空白文档");
    const other = (await (await created).json()).id;
    expect(other).not.toBe(doc);
    try {
      await expect(page).toHaveURL(new RegExp(other));
      await expect(page.getByLabel("文档标题")).toHaveValue("未命名文档");
      expect((await readDocumentText(request, other)).trim()).toBe("");
      await waitForPersistedText(request, doc, "原件刚输入的内容");
      mark(area, "新建空白文档");
    } finally {
      await deleteFixture(request, { artifactId: other, revision: 1 });
    }
  });
  test(area + "手动保存一次，空闲保存按钮无写入", async ({ page, request, doc }) => {
    const save = top(page, "保存");
    const original = await readArtifactRevision(request, doc);
    await expect(save).toBeDisabled();
    await save.evaluate((button: HTMLButtonElement) => button.click());
    expect(await readArtifactRevision(request, doc)).toBe(original);
    checkedGuard("文档", "顶栏", "保存");
    const label = area === "顶栏" ? "保存" : "保存 (⌘S)";
    await body(page).fill("主动保存" + area);
    await run(page, area, label);
    await waitForPersistedText(request, doc, "主动保存" + area);
    await expect(save).toBeDisabled();
    expect(await readArtifactRevision(request, doc)).toBe(original + 1);
    mark(area, label);
  });
  test(area + "切换主题、放映正文、展示章节及退出", async ({ page, request, doc }) => {
    await body(page).fill("演示的内容");
    await waitForPersistedText(request, doc, "演示的内容");
    const revision = await readArtifactRevision(request, doc);
    if (area === "顶栏") await checkHeaderThemes(page, "文档");
    else {
      for (const [, label, id] of themeCycle) {
        await run(page, area, label);
        await expectTheme(page, label, id);
        if (id === "office-dark") {
          await page.reload();
          await expectTheme(page, label, id);
        }
        mark(area, label);
      }
    }
    const label = area === "顶栏" ? "开始演示" : "本地演示";
    await run(page, area, label);
    const dialog = page.getByRole("dialog", { name: "文档演示模式" });
    await dialog.getByRole("button", { name: /下一页/ }).click();
    await expect(dialog.locator(".doc-present__stage")).toContainText("演示的内容");
    await dialog.getByRole("button", { name: "章节目录" }).click();
    await expect(dialog.getByLabel("演示页面列表")).toBeVisible();
    await dialog.getByRole("button", { name: "暗黑幕布" }).click();
    await expect(dialog).toHaveClass(/is-dark/);
    await dialog.getByRole("button", { name: /退出演示/ }).click();
    await expect(dialog).toHaveCount(0);
    expect(await readArtifactRevision(request, doc)).toBe(revision);
    mark(area, label);
  });
}

test("审阅面板和分享链接，实测授予与撤销查看权限", async ({ page, request, doc }) => {
  const initial = await readArtifactRevision(request, doc);
  await top(page, "审阅").click();
  const review = page.getByRole("complementary", { name: "文档审阅" });
  await review.getByRole("button", { name: "关闭", exact: true }).click();
  await expect(review).toHaveCount(0);
  mark("顶栏", "审阅");
  await top(page, "分享").click();
  const panel = page.getByRole("complementary", { name: "文档分享" });
  await expect(panel.getByLabel("文档链接")).toHaveValue(new URL("/?doc=" + doc + "&shared=1", page.url()).href);
  const user = await fixtureMember("reader-" + doc);
  const access = async () => (await request.get(api + doc + "/snapshot", { headers: actorHeaders(user) })).status();
  const blocked = await access();
  expect([403, 404]).toContain(blocked);
  await panel.getByLabel("用户 ID").fill(user);
  await panel.getByRole("button", { name: "保存权限" }).click();
  await expect(panel).toContainText(user + " · 可查看");
  await expect.poll(access).toBe(200);
  await panel.getByRole("button", { name: "移除 " + user }).click();
  await expect.poll(access).toBe(blocked);
  expect(await readArtifactRevision(request, doc)).toBe(initial);
  mark("顶栏", "分享");
});

async function verifyWord(request: APIRequestContext, name: string, buffer: Buffer, text: string) {
  const imported = await request.post(api + "import", {
    multipart: {
      file: { name, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer },
    },
  });
  expect(imported.ok()).toBeTruthy();
  const artifactId = (await imported.json()).id;
  try {
    await waitForPersistedText(request, artifactId, text);
  } finally {
    await deleteFixture(request, { artifactId, revision: 1 });
  }
}

test("四种文件在刚输入后导出，回读正文和文件格式", async ({ page, request, doc }) => {
  const name = await page.getByLabel("文档标题").inputValue();
  for (const [label, ext] of [
    ["导出 Word (.docx)", "docx"],
    ["导出 Markdown (.md)", "md"],
    ["导出网页 (.html)", "html"],
    ["导出纯文本 (.txt)", "txt"],
  ] as const) {
    const text = "当前段落 " + ext + " 你好🌻";
    await body(page).fill(text);
    const waiting = page.waitForEvent("download");
    await menu(page, label);
    const file = await waiting;
    expect(file.suggestedFilename()).toBe(name + "." + ext);
    const data = await readFile(await file.path());
    if (ext === "docx") await verifyWord(request, file.suggestedFilename(), data, text);
    else if (ext === "html") {
      expect(data.toString()).toMatch(/<html/i);
      expect(
        await page.evaluate((html) => new DOMParser().parseFromString(html, "text/html").body.textContent, data.toString()),
      ).toContain(text);
    } else expect(data.toString().trim()).toBe(text);
    expect(await readDocumentText(request, doc)).toContain(text);
    mark("文件菜单", label);
  }
});

test("预览、打印输入、文档信息及快捷键指南", async ({ page, request, doc }) => {
  await page.evaluate(() => {
    window.print = () => {
      document.body.dataset.printContent = document.querySelector("#document-preview-print")?.textContent ?? "";
      window.dispatchEvent(new Event("afterprint"));
    };
  });
  const dialog = (name: string) => page.getByRole("dialog", { name, exact: true });
  for (const label of ["分页预览", "打印 / 另存 PDF"]) {
    const text = "预览中的正文 " + label;
    await body(page).fill(text);
    await menu(page, label);
    const preview = dialog("分页预览");
    await expect(preview.locator(".document-preview__frame")).toContainText(text);
    if (label === "分页预览") expect(await page.locator("body").getAttribute("data-print-content")).toBeNull();
    else await expect.poll(() => page.locator("body").getAttribute("data-print-content")).toContain(text);
    await preview.getByRole("button", { name: "关闭", exact: true }).click();
    await expect(preview).toHaveCount(0);
    mark("文件菜单", label);
  }
  const revision = await readArtifactRevision(request, doc);
  await menu(page, "文档信息");
  const info = dialog("文档信息");
  await expect(info).toContainText(doc);
  await expect(info).toContainText("Revision " + revision);
  await info.getByRole("button", { name: "关闭" }).click();
  await menu(page, "快捷键与 Markdown 指南 (⌘/)");
  const guide = dialog("快捷键与 Markdown 指南");
  await expect(guide).toContainText("常用快捷键");
  await expect(guide).toContainText("Markdown");
  await guide.getByRole("button", { name: "关闭" }).click();
  expect(await readArtifactRevision(request, doc)).toBe(revision);
  mark("文件菜单", "文档信息", "快捷键与 Markdown 指南 (⌘/)");
});

test("命名当前版本并取消草稿、回读该版 Word、独立副本", async ({ page, request, doc }) => {
  const text = "下载当前快照";
  await body(page).fill(text);
  await waitForPersistedText(request, doc, text);
  const rev = await readArtifactRevision(request, doc);
  await menu(page, "历史版本");
  const panel = page.getByRole("complementary", { name: "历史版本" });
  const row = panel.getByRole("listitem").filter({ hasText: "版本 " + rev + "（当前）" });
  await row.getByRole("button", { name: /（当前）/ }).click();
  const click = (name: string) => row.getByRole("button", { name, exact: true }).click();
  const input = row.getByLabel("版本名称");
  await click("命名版本");
  await input.fill("作废名称");
  await click("取消");
  await click("命名版本");
  await expect(input).toHaveValue("");
  mark("历史版本 · 命名", "取消");
  await input.fill("正式稿");
  await click("保存名称");
  await expect(row.locator("small")).toHaveText("正式稿");
  mark("历史版本 · 当前版", "命名版本");
  const waiting = page.waitForEvent("download");
  await click("下载此版");
  const word = await waiting;
  expect(word.suggestedFilename()).toContain("版本" + rev + ".docx");
  await verifyWord(request, word.suggestedFilename(), await readFile(await word.path()), text);
  mark("历史版本 · 当前版", "下载此版");
  const creating = page.waitForResponse(
    (r) => r.url().endsWith("/" + doc + "/revisions/" + rev + "/copy") && r.request().method() === "POST",
  );
  await click("生成副本");
  const artifactId = (await (await creating).json()).id;
  expect(artifactId).not.toBe(doc);
  try {
    await expect(page).toHaveURL(new RegExp(artifactId));
    await expect(body(page)).toHaveText(text);
    await body(page).fill("独立内容");
    await waitForPersistedText(request, artifactId, "独立内容");
    expect(await readDocumentText(request, doc)).toContain(text);
    expect(await readArtifactRevision(request, doc)).toBe(rev);
    mark("历史版本 · 当前版", "生成副本");
  } finally {
    await deleteFixture(request, { artifactId, revision: 1 });
  }
});
