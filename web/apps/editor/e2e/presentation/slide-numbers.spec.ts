import { expect, test } from "@playwright/test";
import type { PresentationDeck } from "@open-office/schema/artifact";
import { insertFixture } from "../support/insertFixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

const area = "插入 · 页脚页码";
const mark = (...labels: string[]) => labels.forEach(label => checkedControl("幻灯片", area, label));
const api = "http://127.0.0.1:8788/api/artifacts";
function numbers(deck: PresentationDeck) {
  return deck.slides.map(slide => slide.nodes.flatMap(node => {
    if (node.kind.type !== "text" || !node.kind.data.slideNumber) return [];
    const { slideNumber, frame } = node.kind.data;
    const { start, end } = slideNumber!;
    expect(Array.from(frame.body.text).slice(start, end).join("")).toBe(String(deck.slides.indexOf(slide) + 1));
    return [{ text: frame.body.text, align: frame.body.paragraphs[0]!.alignment }];
  }));
}

test("幻灯片自动页码批量跳过首页、保留原编号，复制移动删除和 PPTX 回导后仍动态更新", async ({ page, request }, info) => {
  const { id, commit, insert, remove, snapshot } = await insertFixture(request, page, "presentation");
  const dialog = page.getByRole("dialog", { name: "页脚页码" });
  const open = () => insert("页脚页码");
  const action = (name: string) => dialog.getByRole("button", { name, exact: true });
  const thumbs = page.locator(".presentation-studio__thumbnail");
  const home = async (name: string) => {
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await page.getByRole("toolbar", { name: "开始工具栏" }).getByRole("button", { name, exact: true }).click();
  };
  const caption = dialog.getByLabel("页脚文字", { exact: true });
  const position = dialog.getByLabel("页码位置");
  const foot = (n: number) => [{ text: "Spring 2026  |  第 " + n + " 页", align: "center" }];
  const original = (n: number) => [{ text: "第 " + n + " 页", align: "left" }];
  try {
    for (let i = 0; i < 4; i++) await commit(() => insert("空白页面"));
    await thumbs.nth(2).click();
    const before = await snapshot();
    await open();
    await caption.fill("未提交文字");
    await action("取消").click();
    await open();
    await expect(caption).toHaveValue("插入操作回归");
    await action("关闭页脚页码").click();
    await open();
    await page.keyboard.press("Escape");
    await expect(dialog).toBeHidden();
    expect(await snapshot()).toEqual(before);
    mark("取消", "关闭页脚页码");
    await open();
    await caption.fill("");
    await position.selectOption("left");
    const single = await commit(() => action("应用到当前页").click());
    expect(numbers(single)).toEqual([[], [], original(3), []]);
    await open();
    await expect(action("应用到当前页")).toBeDisabled();
    await action("应用到当前页").evaluate(el => (el as HTMLButtonElement).click());
    expect((await snapshot()).model).toEqual(single);
    checkedGuard("幻灯片", area, "应用到当前页");
    await caption.fill("Spring 2026");
    for (const align of ["left", "right", "center"]) {
      await position.selectOption(align);
      await expect(dialog.locator(".ppt-footer-settings__preview")).toHaveCSS("text-align", align);
    }
    await dialog.getByLabel("批量添加时跳过首页").check();
    await expect(dialog).toContainText("批量添加将修改 2 页");
    await info.attach("slide-number-dialog.png", { body: await page.screenshot(), contentType: "image/png" });
    const assigned = await commit(() => action("应用到全部").click());
    expect(numbers(assigned)).toEqual([[], foot(2), original(3), foot(4)]);
    await open();
    await dialog.getByLabel("批量添加时跳过首页").check();
    await expect(action("应用到全部")).toBeDisabled();
    await action("应用到全部").evaluate(el => (el as HTMLButtonElement).click());
    await action("取消").click();
    expect((await snapshot()).model).toEqual(assigned);
    checkedGuard("幻灯片", area, "应用到全部");
    mark("页脚文字", "页码位置", "批量添加时跳过首页", "应用到当前页", "应用到全部");
    expect(await commit(() => home("撤销"))).toEqual(single);
    expect(await commit(() => home("重做"))).toEqual(assigned);
    await thumbs.nth(2).click();
    const copy = await commit(() => home("复制当前幻灯片"));
    expect(numbers(copy)).toEqual([[], foot(2), original(3), original(4), foot(5)]);
    await thumbs.nth(1).click();
    const moved = await commit(() => home("下移幻灯片"));
    expect(numbers(moved)).toEqual([[], original(2), foot(3), original(4), foot(5)]);
    await thumbs.nth(1).click();
    const deleted = await commit(() => home("删除当前幻灯片"));
    expect(numbers(deleted)).toEqual([[], foot(2), original(3), foot(4)]);
    await page.reload();
    await thumbs.nth(1).click();
    await expect(page.locator(".presentation-studio__stage")).toContainText("Spring 2026 | 第 2 页");
    await home("播放演示");
    const player = page.locator(".presentation-playback__slide");
    await expect(player).toBeVisible();
    if (!(await player.innerText()).includes("Spring")) await page.keyboard.press("ArrowRight");
    await expect(player).toContainText("第 2 页");
    await info.attach("slide-number-show.png", { body: await page.screenshot(), contentType: "image/png" });
    await page.keyboard.press("Escape");
    const response = await request.get(api + "/" + id + "/export/pptx");
    expect(response.ok()).toBe(true);
    const file = { name: "numbers.pptx", mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation", buffer: await response.body() };
    await info.attach(file.name, { body: file.buffer, contentType: file.mimeType });
    const imported = await request.post(api + "/import", { multipart: { file } });
    expect(imported.ok(), await imported.text()).toBe(true);
    const artifactId = (await imported.json()).id;
    try {
      const read = async () => (await (await request.get(api + "/" + artifactId + "/snapshot")).json()).artifact;
      const restored = await read();
      expect(numbers(restored.payload.data)).toEqual(numbers(deleted));
      await page.goto("/?doc=" + artifactId);
      await thumbs.nth(1).click();
      await home("上移幻灯片");
      await expect.poll(async () => (await read()).revision).toBe(restored.revision + 1);
      expect(numbers((await read()).payload.data)).toEqual([foot(1), [], original(3), foot(4)]);
    } finally { await deleteFixture(request, { artifactId, revision: 1 }); }
    expect((await snapshot()).model).toEqual(deleted);
  } finally { await remove(); }
});

test("协作者占用目标页时阻止批量添加，远端提交后旧页码草稿不能覆盖新版本", async ({ page, request, browser }, info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要多身份服务");
  const file = await insertFixture(request, page, "presentation");
  const peer = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": "design-01" } });
  const url = api + "/" + file.id;
  const dialog = page.getByRole("dialog", { name: "页脚页码" });
  const all = dialog.getByRole("button", { name: "应用到全部" });
  const current = dialog.getByRole("button", { name: "应用到当前页" });
  try {
    await file.commit(() => file.insert("空白页面"));
    await file.commit(() => file.insert("文本框"));
    await file.commit(() => file.insert("空白页面"));
    await page.locator(".presentation-studio__thumbnail").last().click();
    expect((await request.put(url + "/collaborators/design-01", { data: { role: "editor" } })).ok()).toBeTruthy();
    await peer.goto("/?doc=" + file.id + "&shared=1");
    await peer.locator(".presentation-studio__thumbnail").first().click();
    await file.insert("页脚页码");
    const caption = dialog.getByLabel("页脚文字");
    await caption.fill("核对中");
    const before = await file.snapshot();
    const text = peer.getByLabel("底部备注栏");
    await expect(text).toBeEnabled();
    await text.fill("协作版");
    await expect(dialog.getByRole("alert")).toContainText("其他人编辑");
    await expect(current).toBeEnabled();
    await expect(all).toBeDisabled();
    await all.evaluate(el => (el as HTMLButtonElement).click());
    expect(await file.snapshot()).toEqual(before);
    await dialog.getByLabel("批量添加时跳过首页").check();
    await expect(all).toBeEnabled();
    await text.blur();
    await expect(dialog.getByRole("alert")).toContainText("文稿已更新");
    await expect(caption).toHaveValue("核对中");
    await info.attach("slide-number-conflict.png", { body: await page.screenshot(), contentType: "image/png" });
    for (const control of [all,current]) {
      await expect(control).toBeDisabled();
      await control.evaluate(el => (el as HTMLButtonElement).click());
    }
    const saved = await file.snapshot();
    expect(saved.revision).toBe(before.revision+1);
    expect(numbers(saved.model)).toEqual([[],[]]);
    await dialog.getByRole("button", { name: "取消" }).click();
    await file.insert("页脚页码");
    const single = await file.commit(() => current.click());
    expect(numbers(single).map(items => items.length)).toEqual([0, 1]);
    await file.insert("页脚页码");
    const updated = await file.commit(() => all.click());
    expect(updated.slides[0]!.notes).toBe("协作版");
    expect(numbers(updated).map(items => items.length)).toEqual([1, 1]);
    mark("应用到当前页", "应用到全部");
    for (const name of ["应用到全部", "应用到当前页"]) checkedGuard("幻灯片", area, name);
  } finally { await peer.close(); await file.remove(); }
});
