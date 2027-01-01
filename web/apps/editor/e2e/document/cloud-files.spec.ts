import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { test, expect, type Page, type APIRequestContext } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import {
  createDocumentFixture,
  deleteFixture,
  openDocument,
  readArtifactRevision,
  waitForPersistedText,
} from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const base = "http://127.0.0.1:8788/api/artifacts/";
const area = "插入云文件";
const dialog = (page: Page) => page.getByRole("dialog", { name: area });
const button = (page: Page, name: string) => dialog(page).getByRole("button", { name, exact: true });
const ribbon = (page: Page, name: string) =>
  page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
async function open(page: Page, id: string) {
  await openDocument(page, id);
  await page.locator(".block-row__content").first().click();
  await tab(page, "插入");
  await ribbon(page, "云文件").click();
  await expect(dialog(page)).toBeVisible();
}
async function choose(page: Page, title: string) {
  await dialog(page).getByLabel("搜索云文件").fill(title);
  await dialog(page)
    .getByRole("group", { name: "来源文件" })
    .getByRole("button")
    .filter({ hasText: title })
    .click();
}
const check = (...names: string[]) => names.forEach((name) => checkedControl("文档", area, name));
async function read(request: APIRequestContext, id: string) {
  const { artifact } = (await (await request.get(base + id + "/snapshot")).json()) as SnapshotEnvelope;
  if (artifact.payload.kind !== "document") throw new Error("需要文档");
  return { revision: artifact.revision, model: artifact.payload.data };
}
async function assets(request: APIRequestContext, id: string) {
  return (await (await request.get(base + id + "/assets")).json()).assets;
}
test("工作区版本、导入原件和在用附件复制到正文，独立下载、整批撤销重做", async ({ request, page }, info) => {
  const dest = await createDocumentFixture(request, "评审记录");
  const title = "项目报告-" + dest.artifactId.slice(-6);
  const raw = await (await request.get(base + dest.artifactId + "/export/docx")).body();
  const upload = await request.post(base + "import", {
    multipart: {
      file: {
        name: title + ".docx",
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        buffer: raw,
      },
    },
  });
  expect(upload.ok(), await upload.text()).toBeTruthy();
  const { id } = await upload.json();
  let removed = false;
  try {
    await openDocument(page, id);
    const first = page.locator(".block-row__content").first();
    await first.fill("新版内容");
    await waitForPersistedText(request, id, "新版内容");
    const rev = await readArtifactRevision(request, id);
    await tab(page, "插入");
    const chooser = page.waitForEvent("filechooser");
    await ribbon(page, "本地文件").click();
    const bytes = Buffer.from("合同附件\n\x00\xff");
    await (await chooser).setFiles({ name: "报价.txt", mimeType: "text/plain", buffer: bytes });
    await expect.poll(() => readArtifactRevision(request, id)).toBe(rev + 1);
    const staged = await request.post(base + id + "/assets", {
      multipart: { file: { name: "未发布.txt", mimeType: "text/plain", buffer: bytes } },
    });
    expect(staged.ok()).toBeTruthy();
    const source = await read(request, id);
    const originalAssets = await assets(request, id);
    const before = await read(request, dest.artifactId);
    await open(page, dest.artifactId);
    const dlg = dialog(page);
    await expect(button(page, "插入副本")).toBeDisabled();
    checkedGuard("文档", area, "插入副本");
    await dlg.getByLabel("搜索云文件").fill("评审记录");
    await expect(dlg.getByRole("group", { name: "来源文件" })).toContainText("没有匹配");
    await dlg.getByLabel("云文件范围").selectOption("我的文件");
    await choose(page, title);
    await expect(dlg.getByRole("checkbox")).toHaveCount(3);
    await expect(dlg).not.toContainText("未发布");
    for (const key of [/报价.txt/, /导入原件/, /当前版本/]) await dlg.getByRole("checkbox", { name: key }).check();
    await button(page, "移除 报价.txt").click();
    await expect(dlg.getByText("已选 2 项")).toBeVisible();
    await dlg.getByRole("checkbox", { name: /报价.txt/ }).check();
    await expect(dlg.getByText("已选 3 项")).toBeVisible();
    await info.attach("cloud.png", { body: await page.screenshot(), contentType: "image/png" });
    await button(page, "插入副本").click();
    await expect(dlg).toBeHidden();
    await expect.poll(() => readArtifactRevision(request, dest.artifactId)).toBe(before.revision + 1);
    const saved = await read(request, dest.artifactId);
    const files = saved.model.root.slice(1).map((blockId) => {
      const data = saved.model.blocks.find((b) => b.id === blockId)!.data;
      if (data.type !== "attachment") throw new Error("应为附件");
      return data.data;
    });
    expect(files.map((f) => f.fileName)).toEqual([title + "（原件）.docx", title + ".docx", "报价.txt"]);
    expect(
      files.every((f) => !originalAssets.some((source: { assetId: string }) => source.assetId === f.assetId)),
    ).toBe(true);
    expect(JSON.stringify(saved)).not.toContain(id);
    expect(await read(request, id)).toEqual(source);
    expect((await request.delete(base + id)).ok()).toBeTruthy();
    removed = true;
    await page.reload();
    const download = async (name: string) => {
      const result = page.waitForEvent("download");
      await page.getByRole("link", { name: "下载 " + name, exact: true }).click();
      const file = await result;
      expect(file.suggestedFilename()).toBe(name);
      return readFile(await file.path());
    };
    expect(await download(title + "（原件）.docx")).toEqual(raw);
    expect(await download("报价.txt")).toEqual(bytes);
    const docx = await download(title + ".docx");
    const imported = await request.post(base + "import", {
      multipart: {
        file: {
          name: "副本.docx",
          mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          buffer: docx,
        },
      },
    });
    expect(imported.ok()).toBeTruthy();
    const copy = (await imported.json()).id;
    try {
      expect(JSON.stringify((await read(request, copy)).model)).toContain("新版内容");
    } finally {
      await request.delete(base + copy);
    }
    await tab(page, "开始");
    await ribbon(page, "撤销").click();
    await expect
      .poll(() => read(request, dest.artifactId))
      .toEqual({ revision: before.revision + 2, model: before.model });
    await ribbon(page, "重做").click();
    await expect
      .poll(() => read(request, dest.artifactId))
      .toEqual({ revision: before.revision + 3, model: saved.model });
    await info.attach("copies.png", { body: await page.screenshot(), contentType: "image/png" });
    checkedControl("文档", "插入", "云文件");
    check("搜索云文件", "云文件范围", "插入副本");
  } finally {
    if (!removed) await request.delete(base + id);
    await deleteFixture(request, dest);
  }
});

test("微云分享链接拒绝登录地址和仿冒域名，插入、重开、撤销和只读保护", async ({ request, page }, info) => {
  const dest = await createDocumentFixture(request, "阅读材料");
  try {
    const before = await read(request, dest.artifactId);
    await open(page, dest.artifactId);
    const dlg = dialog(page);
    for (const action of ["关闭云文件窗口", "取消"]) {
      await button(page, action).click();
      await expect(dlg).toBeHidden();
      expect(await read(request, dest.artifactId)).toEqual(before);
      await ribbon(page, "云文件").click();
      check(action);
    }
    await button(page, "微云分享链接").click();
    await button(page, "工作区文件").click();
    await expect(dlg.getByLabel("搜索云文件")).toBeVisible();
    await button(page, "微云分享链接").click();
    const field = dlg.getByLabel("微云链接");
    for (const invalid of [
      "https://www.weiyun.com/login",
      "https://share.weiyun.com.example.org/test",
      "https://share.weiyun.com/test?code=123",
      "http://share.weiyun.com/test",
    ]) {
      await field.fill(invalid);
      await expect(dlg.getByRole("alert")).toContainText("分享地址");
      await expect(button(page, "插入链接")).toBeDisabled();
    }
    checkedGuard("文档", area, "插入链接");
    const url = "https://share.weiyun.com/ExampleAb1";
    await field.fill(url);
    await dlg.getByLabel("链接显示文字").fill("会议资料");
    await page.setViewportSize({ width: 390, height: 844 });
    expect(await dlg.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
    await info.attach("weiyun.png", { body: await page.screenshot(), contentType: "image/png" });
    await button(page, "插入链接").click();
    await expect(dlg).toBeHidden();
    await expect.poll(() => readArtifactRevision(request, dest.artifactId)).toBe(before.revision + 1);
    expect((await read(request, dest.artifactId)).model.blocks[1]).toMatchObject({
      content: { text: "会议资料" },
      data: { type: "link", data: { url } },
    });
    await page.setViewportSize({ width: 1440, height: 960 });
    await page.reload();
    await expect(page.getByRole("link", { name: "打开链接：" + url, exact: true })).toHaveAttribute("href", url);
    await tab(page, "开始");
    await ribbon(page, "撤销").click();
    await expect
      .poll(() => read(request, dest.artifactId))
      .toEqual({ revision: before.revision + 2, model: before.model });
    check("工作区文件", "微云分享链接", "微云链接", "链接显示文字", "插入链接");
    await tab(page, "审阅");
    await ribbon(page, "限制编辑").click();
    await page.getByRole("dialog", { name: "限制编辑" }).getByRole("button", { name: "仅本窗口只读" }).click();
    await tab(page, "插入");
    await expect(ribbon(page, "云文件")).toBeDisabled();
    await ribbon(page, "云文件").evaluate((el) => (el as HTMLButtonElement).click());
    await expect(dlg).toBeHidden();
    checkedControl("文档", "插入", "云文件");
    checkedGuard("文档", "插入", "云文件");
  } finally {
    await deleteFixture(request, dest);
  }
});

test("跨文件多选时后一个版本改变，清理首个暂存副本，刷新后只提交一次", async ({ request, page }) => {
  const dest = await createDocumentFixture(request, "汇总资料");
  const titles = ["甲-", "乙-"].map((s) => s + dest.artifactId.slice(-8));
  const sources = await Promise.all(titles.map((title) => createDocumentFixture(request, title)));
  try {
    const before = await read(request, dest.artifactId);
    const selection = async () => {
      for (const name of titles) {
        await choose(page, name);
        await dialog(page)
          .getByRole("checkbox", { name: /当前版本/ })
          .check();
      }
      await expect(dialog(page)).toContainText("已选 2 项");
    };
    await open(page, dest.artifactId);
    await selection();
    const other = await page.context().newPage();
    try {
      await openDocument(other, sources[1]!.artifactId);
      await other.locator(".block-row__content").first().fill("更新后的资料");
      await waitForPersistedText(request, sources[1]!.artifactId, "更新后的资料");
    } finally {
      await other.close();
    }
    const responses: number[] = [];
    page.on("response", (res) => {
      if (res.url().endsWith("/assets/from-cloud")) responses.push(res.status());
    });
    await button(page, "插入副本").click();
    await expect(dialog(page).getByRole("alert")).toContainText("源文件已变化");
    expect(responses).toEqual([201, 409]);
    expect(await read(request, dest.artifactId)).toEqual(before);
    expect(await assets(request, dest.artifactId)).toHaveLength(0);
    await button(page, "刷新").click();
    await expect(dialog(page).getByRole("alert")).toHaveCount(0);
    await selection();
    await button(page, "插入副本").click();
    await expect(dialog(page)).toBeHidden();
    await expect.poll(() => readArtifactRevision(request, dest.artifactId)).toBe(before.revision + 1);
    expect(await assets(request, dest.artifactId)).toHaveLength(2);
    check("刷新");
  } finally {
    for (const f of [...sources, dest]) await deleteFixture(request, f);
  }
});

test("来源在选择后关闭复制权限，拒绝跨账号复制且保留原文", async ({ request, browser }, info) => {
  const dest = await createDocumentFixture(request, "共享文档");
  const title = "共享资料-" + dest.artifactId.slice(-8);
  const source = await createDocumentFixture(request, title);
  const peer = await fixtureMember("copy-" + dest.artifactId.slice(-8));
  const page = await browser.newPage({
    ...actorSession(actorHeaders(peer)),
    viewport: { width: 1440, height: 960 },
  });
  try {
    for (const [id, role] of [
      [source.artifactId, "viewer"],
      [dest.artifactId, "editor"],
    ])
      expect((await request.put(base + id + "/collaborators/" + peer, { data: { role } })).ok()).toBeTruthy();
    const before = await read(request, dest.artifactId);
    await open(page, dest.artifactId);
    await dialog(page).getByLabel("云文件范围").selectOption("与我共享");
    await choose(page, title);
    await dialog(page)
      .getByRole("checkbox", { name: /当前版本/ })
      .check();
    const url = base + source.artifactId + "/security";
    const policy = await (await request.get(url)).json();
    expect((await request.put(url, { data: { ...policy, allowCopy: false } })).ok()).toBeTruthy();
    await button(page, "插入副本").click();
    await expect(dialog(page).getByRole("alert")).toContainText("无法复制");
    await expect(button(page, "插入副本")).toBeDisabled();
    await choose(page, title);
    await expect(dialog(page).getByRole("alert")).toContainText("无法复制");
    await expect(dialog(page).getByRole("checkbox")).toHaveCount(0);
    await info.attach("revoked.png", { body: await page.screenshot(), contentType: "image/png" });
    expect(await assets(request, dest.artifactId)).toEqual([]);
    expect(await read(request, dest.artifactId)).toEqual(before);
  } finally {
    await page.close();
    await deleteFixture(request, source);
    await deleteFixture(request, dest);
  }
});
