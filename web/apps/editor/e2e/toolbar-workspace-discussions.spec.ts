import { actorHeaders, actorSession, fixtureMember } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { test, expect, type Page } from "@playwright/test";
import { insertFixture } from "./support/insertFixture.js";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts/";
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
for (const [kind, editor, target] of [
  ["presentation", "幻灯片", "幻灯片"], ["mindmap", "思维导图", "主题"],
] as const) test(editor + "评论跟随对象，通知定位和查看者回复受文件权限控制", async ({ page, request, browser }, info) => {
  test.setTimeout(90000);
  const file = await insertFixture(request, page, kind);
  const guest = await fixtureMember("guest" + randomUUID().slice(0, 6));
  const peer = await browser.newPage(actorSession(actorHeaders(guest)));
  const mark = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl(editor, area, label));
  const url = root + file.id;
  const panel = (p: Page) => p.getByRole("complementary", { name: editor + "评论" });
  const own = panel(page);
  const read = panel(peer);
  const action = (name: string) => own.getByRole("button", { name, exact: true });
  const policy = async (allowComments: boolean) => {
    const security = await (await request.get(url + "/security")).json();
    expect((await request.put(url + "/security", { data: { ...security, allowCopy: false, allowComments } })).ok()).toBeTruthy();
    await peer.evaluate(() => window.dispatchEvent(new Event("focus")));
  };
  const reviewTab = () => page.getByRole("tab", { name: "审阅", exact: true }).click();
  try {
    expect((await request.put(url + "/collaborators/" + guest, { data: { role: "viewer" } })).ok()).toBeTruthy();
    let id: string;
    if (kind === "presentation") {
      await reviewTab();
      await expect(button(page, "添加评论")).toBeDisabled();
      await button(page, "添加评论").evaluate((el: HTMLButtonElement) => el.click());
      await expect(own).toHaveCount(0);
      checkedGuard(editor, "审阅", "添加评论");
      await page.getByRole("tab", { name: "开始", exact: true }).click();
      await file.commit(() => button(page, "创建首张幻灯片").click());
      await file.commit(() => button(page, "文本框").click());
      const node = page.locator(".presentation-studio__stage .presentation-studio__node").first();
      await node.click();
      id = (await node.getAttribute("data-node-id"))!;
      await reviewTab();
      await button(page, "添加评论").click();
    } else {
      const center = page.locator(".mindmap-node").first();
      await file.commit(async () => {
        await center.click({ button: "right" });
        await file.item("添加子主题 Tab").click();
        await page.getByRole("textbox", { name: "主题文字" }).press("Escape");
      });
      const child = page.locator(".mindmap-node.is-selected");
      id = (await child.getAttribute("data-node-id"))!;
      await child.click({ button: "right" });
      await file.item("添加评论").click();
    }
    expect(id).toBeTruthy();
    const field = own.getByLabel("评论内容");
    await expect(field).toBeEnabled();
    mark(kind === "presentation" ? "审阅" : "主题右键", "添加评论");
    await expect(action("发送评论")).toBeDisabled();
    await field.fill("请检查尺寸 @" + guest);
    await action("发送评论").click();
    await expect(own.getByRole("article")).toContainText("请检查尺寸");
    mark("新建评论", "评论内容", "发送评论");
    await action("关闭评论").click();
    await expect(own).toBeHidden();
    mark("评论讨论", "关闭评论");
    const { threads: [thread] } = await (await request.get(url + "/reviews")).json();
    expect(thread.anchor).toMatchObject(kind === "presentation" ? { objectId: id } : { topicId: id });
    if (kind === "presentation") {
      await file.commit(() => file.insert("空白页面"));
      await reviewTab();
      await button(page, "评论列表").click();
      await expect(own).toBeVisible();
      mark("审阅", "评论列表");
      await action("关闭评论").click();
    } else {
      await page.locator(".mindmap-node").first().click();
      await page.locator(".mm-toolbar").getByText("添加评论", { exact: true }).click();
      await expect(field).toBeEnabled();
      mark("主工具栏", "添加评论");
      await action("关闭评论").click();
    }
    const before = await file.snapshot();
    const selected = page.locator((kind === "presentation" ? ".presentation-studio__node" : ".mindmap-node") + '[data-node-id="' + id + '"].is-selected').first();
    await expect(selected).toBeHidden();
    await button(page, editor + "评论列表").click();
    const search = own.getByLabel("搜索" + editor + "评论");
    await search.fill("不存在");
    await expect(own.getByText("没有匹配的评论")).toBeVisible();
    await search.fill("尺寸");
    await own.getByText(/请检查尺寸/).click();
    await expect(selected).toBeVisible();
    await action("定位" + target).click();
    await expect(selected).toBeVisible();
    mark("顶栏", editor + "评论列表");
    mark("评论列表", "搜索" + editor + "评论");
    mark("评论讨论", "定位" + target);
    await page.screenshot({ path: info.outputPath("discussion.png") });
    await peer.goto("/?doc=" + file.id + "&shared=1&reviewThread=" + thread.threadId);
    await expect(read.getByText(/请检查尺寸/)).toBeVisible();
    await expect(read.getByText("当前仅可查看评论")).toBeVisible();
    await expect(read.getByLabel("回复内容")).toHaveCount(0);
    if (kind === "presentation") await expect(peer.getByLabel("评论对象")).toBeVisible();
    else await expect(peer.getByRole("button", { name: "选择主题 分支主题", pressed: true })).toBeVisible();
    await policy(true);
    await expect(read.getByLabel("回复内容")).toBeEnabled();
    await expect(button(peer, "解决评论")).toHaveCount(0);
    await read.getByLabel("回复内容").fill("查看者 已确认");
    await button(peer, "发送回复").click();
    await expect(read.getByRole("article").filter({ hasText: "查看者 已确认" })).toBeVisible();
    await page.bringToFront();
    await page.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(own.getByText("查看者 已确认")).toBeVisible();
    await own.getByLabel("回复内容").fill("已核实");
    await action("发送回复").click();
    await expect(own.getByRole("article").filter({ hasText: "已核实" })).toBeVisible();
    mark("评论讨论", "回复内容", "发送回复");
    await action("解决评论").click();
    await expect(own.getByText("这条评论已解决")).toBeVisible();
    mark("评论讨论", "解决评论");
    await action("‹ 全部评论").click();
    await action("已解决").click();
    await own.getByText(/请检查尺寸/).click();
    await action("定位" + target).click();
    await expect(selected).toBeVisible();
    await action("关闭评论").click();
    await expect(own).toBeHidden();
    mark("已解决评论", "‹ 全部评论", "定位" + target, "关闭评论");
    await button(page, editor + "评论列表").click();
    await action("已解决").click();
    await own.getByText(/请检查尺寸/).click();
    await action("重新打开").click();
    await expect(own.getByLabel("回复内容")).toBeEnabled();
    mark("已解决评论", "重新打开");
    await action("‹ 全部评论").click();
    await action("未解决").click();
    await expect(own.getByText(/请检查尺寸/)).toBeVisible();
    mark("评论讨论", "‹ 全部评论");
    mark("评论列表", "已解决", "未解决");
    await action("添加评论").click();
    await field.fill("备用草稿");
    await action("‹ 全部评论").click();
    await action("添加评论").click();
    await expect(field).toHaveValue("备用草稿");
    await action("关闭评论").click();
    await expect(own).toBeHidden();
    mark("新建评论", "‹ 全部评论", "关闭评论");
    mark("评论列表", "添加评论");
    await button(page, editor + "评论列表").click();
    await action("关闭评论").click();
    await expect(own).toBeHidden();
    mark("评论列表", "关闭评论");
    await button(peer, "‹ 全部评论").click();
    await read.getByRole("button", { name: "添加评论" }).click();
    await read.getByLabel("评论内容").fill("补充问题");
    expect(await file.snapshot()).toEqual(before);
    const fresh = await file.commit(async () => {
      if (kind === "presentation") await file.insert("空白页面");
      else {
        await page.locator(".mindmap-node").first().click({ button: "right" });
        await file.item("添加子主题 Tab").click();
        await page.getByRole("textbox", { name: "主题文字" }).press("Escape");
      }
    });
    await peer.bringToFront();
    await peer.evaluate(() => window.dispatchEvent(new Event("focus")));
    await expect(button(peer, "刷新文件")).toBeVisible();
    await expect(button(peer, "发送评论")).toBeDisabled();
    await button(peer, "刷新文件").click();
    await expect(button(peer, "发送评论")).toBeEnabled();
    await expect(read.getByLabel("评论内容")).toHaveValue("补充问题");
    await button(peer, "发送评论").click();
    await expect(read.getByRole("article").filter({ hasText: "补充问题" })).toBeVisible();
    await peer.screenshot({ path: info.outputPath("reader.png") });
    const pages = await (await request.get(url + "/reviews")).json();
    expect(pages.threads).toHaveLength(2);
    const second = pages.threads.find((v: { threadId: string }) => v.threadId !== thread.threadId);
    expect(second.anchor).toEqual(kind === "presentation"
      ? { version: 1, revision: before.revision + 1, slideId: thread.anchor.slideId }
      : { version: 1, revision: before.revision + 1, topicId: id });
    await policy(false);
    await expect(read.getByLabel("回复内容")).toHaveCount(0);
    await expect(read.getByText("当前仅可查看评论")).toBeVisible();
    expect(await file.snapshot()).toEqual({ revision: before.revision + 1, model: fresh });
  } finally {
    await peer.close();
    await file.remove();
  }
});
