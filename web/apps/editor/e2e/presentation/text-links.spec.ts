import { actorHeaders, actorSession } from "../support/officeIdentity.js";
import { expect, test } from "@playwright/test";
import type { PresentationDeck } from "@open-office/schema/artifact";
import { insertFixture } from "../support/insertFixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

const api = "http://127.0.0.1:8788/api/artifacts";
const source = "https://example.test/product?a=1&b=2#intro";
const tip = '查看 "详情" & <方案>';
const mark = (...labels: string[]) => labels.forEach(label => checkedControl("幻灯片", "文字链接", label));

function runs(deck: PresentationDeck) {
  const node = deck.slides[0]!.nodes.find(item => item.kind.type === "text");
  if (node?.kind.type !== "text") throw new Error("缺少文字");
  const body = node.kind.data.frame.body;
  expect(body.text).toBe("前🎨方案及后文");
  return body.runs.map(r => [[...body.text].slice(r.start,r.end).join(""),r.style.bold,r.style.link]);
}

test("幻灯片选中文字新增、修改、移除链接，放映与 PPTX 往返保持范围和提示", async ({ page, request, context }, info) => {
  const {id, insert, snapshot, commit, remove, button} = await insertFixture(request, page, "presentation");
  const editor = page.getByLabel("编辑文本对象");
  const node = page.locator(".presentation-studio__node").first();
  const edit = button("设置所选文字链接");
  const dialog = page.getByRole("dialog", {name:"文字链接"});
  const address = dialog.getByLabel("链接地址");
  const screenTip = dialog.getByLabel("屏幕提示");
  const apply = dialog.getByRole("button", { name: "应用", exact: true });
  const save = () => commit(() => editor.press("ControlOrMeta+Enter"));
  const select = async (end = 5) => {
    await editor.evaluate((el: HTMLTextAreaElement, end) => {
      el.focus();
      el.setSelectionRange(3, end);
      document.dispatchEvent(new Event("selectionchange"));
    },end);
    await expect(edit).toBeEnabled();
  };
  const expected = [["前🎨",false,undefined],["方案",true,{url:source,tooltip:tip}],["及后文",false,undefined]];
  let requests = 0;
  await context.route("https://example.test/**", route => {
    requests++;
    return route.fulfill({ contentType:"text/html", body:"<title>演示链接</title>" });
  });
  try {
    await commit(() => insert("空白页面"));
    await commit(() => insert("文本框"));
    const before = await snapshot();
    await node.dblclick();
    await editor.fill("前🎨方案及后文");
    await expect(edit).toBeDisabled();
    await edit.evaluate(el => (el as HTMLButtonElement).click());
    await expect(dialog).toHaveCount(0);
    checkedGuard("幻灯片","文字链接","设置所选文字链接");
    await select();
    await button("加粗所选文字").click();
    await edit.click();
    await address.fill("file:///tmp/private");
    await expect(apply).toBeDisabled();
    await dialog.getByRole("button", {name:"取消"}).click();
    await editor.press("ControlOrMeta+k");
    await expect(address).toHaveValue("");
    await button("关闭链接设置").click();
    await expect(editor).toBeFocused();
    await insert("链接");
    await address.fill("https://example.test/old");
    await screenTip.fill("😃".repeat(128));
    await expect(apply).toBeDisabled();
    await apply.evaluate(el => (el as HTMLButtonElement).click());
    await expect(dialog).toBeVisible();
    await screenTip.fill("第一版");
    await apply.click();
    await expect(edit).toHaveAttribute("aria-pressed","true");
    expect(await snapshot()).toEqual(before);
    mark("关闭链接设置", "取消");
    await select(3);
    await edit.click();
    await expect(address).toHaveValue("https://example.test/old");
    await expect(screenTip).toHaveValue("第一版");
    await address.fill(source);
    await screenTip.fill(tip);
    await info.attach("inline-link-dialog.png", {body:await page.screenshot(),contentType:"image/png"});
    await apply.click();
    const added = await save();
    expect(runs(added)).toEqual(expected);
    const link = page.getByRole("link",{name:"方案", exact:true});
    await expect(page.locator(".presentation-studio__thumbnail").getByRole("link")).toHaveCount(0);
    await expect(link).toHaveAttribute("href",source);
    await expect(link).toHaveAttribute("title",tip);
    mark("设置所选文字链接","链接地址","屏幕提示","应用");
    checkedGuard("幻灯片","文字链接","应用");
    await node.press("F2");
    await select();
    await editor.press("ControlOrMeta+k");
    await button("移除链接").click();
    const removed = await save();
    expect(runs(removed)[1]).toEqual(["方案",true,undefined]);
    await expect(link).toHaveCount(0);
    mark("移除链接");
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    expect(runs(await commit(() => button("撤销").click()))).toEqual(expected);
    expect(runs(await commit(() => button("重做").click()))).toEqual(runs(removed));
    expect(runs(await commit(() => button("撤销").click()))).toEqual(expected);
    await page.getByLabel("幻灯片舞台", {exact:true}).click({ position:{ x:8, y:8 } });
    await insert("链接");
    const card = page.getByRole("dialog",{name:"插入链接"});
    await card.getByLabel("链接地址").fill("https://example.test/card");
    await card.getByLabel("显示文字").fill("产品手册");
    await card.getByLabel("屏幕提示").fill("查看手册");
    await commit(() => card.getByRole("button",{name:"插入",exact:true}).click());
    await commit(() => insert("空白页面"));
    await page.reload();
    await expect(link).toHaveAttribute("title",tip);
    const exportBase = api + "/" + id + "/export/";
    for (const format of ["html","md"]) {
      const response=await request.get(exportBase + format);
      expect(response.ok()).toBeTruthy();
      const content=await response.text();
      expect(content).toContain(format === "html" ? source.replace("&","&amp;") : source);
      expect(content).toContain("方案");
      expect(content).not.toContain("<方案>");
      if(format === "html") expect(content).toContain('title="查看 &quot;详情&quot; &amp; &lt;方案&gt;"');
    }
    const pptx = await request.get(exportBase + "pptx");
    expect(pptx.ok()).toBeTruthy();
    expect(pptx.headers()["x-pptx-losses"]).toBeFalsy();
    const file={name:"text-links.pptx",mimeType:"application/vnd.openxmlformats-officedocument.presentationml.presentation",buffer:await pptx.body()};
    await info.attach(file.name,{body:file.buffer,contentType:file.mimeType});
    const imported=await request.post(api + "/import",{multipart:{file}});
    expect(imported.ok(),await imported.text()).toBeTruthy();
    const artifactId=(await imported.json()).id;
    try {
      const restored=(await (await request.get(api+"/"+artifactId+"/snapshot")).json()).artifact.payload.data;
      expect(runs(restored)).toEqual(expected);
      expect(restored.slides[0].nodes[1]).toMatchObject({name:"产品手册",kind:{type:"embed",data:{source:"https://example.test/card",tooltip:"查看手册"}}});
      await page.goto("/?doc="+artifactId);
      await expect(link).toHaveAttribute("href",source);
      await page.getByRole("tab",{name:"放映",exact:true}).click();
      await button("从头播放").click();
      const slide = page.getByRole("group", { name: "当前幻灯片，点击播放下一步" });
      const playing=slide.getByRole("link",{name:"方案"});
      await expect(playing).toHaveAttribute("title",tip);
      await expect(slide.getByRole("link")).toHaveCount(2);
      const [cardBox, textBox] = await Promise.all([
        slide.getByRole("link", { name: "打开 产品手册" }).boundingBox(), playing.boundingBox(),
      ]);
      if (!cardBox || !textBox) throw Error("链接未显示");
      expect(cardBox.y >= textBox.y + textBox.height || cardBox.y + cardBox.height <= textBox.y ||
        cardBox.x >= textBox.x + textBox.width || cardBox.x + cardBox.width <= textBox.x).toBe(true);
      expect(requests).toBe(0);
      await info.attach("inline-link-show.png",{body:await page.screenshot(),contentType:"image/png"});
      const popup = page.waitForEvent("popup");
      await playing.press("Enter");
      const tab = await popup;
      await expect(tab).toHaveURL(source);
      await tab.close();
      await expect(playing).toBeVisible();
      expect(requests).toBe(1);
    } finally {await deleteFixture(request,{artifactId, revision:1});}
  } finally {await remove();}
});

test("选中文本框可整框应用链接，Ctrl/⌘+K 编辑或移除，取消不提交", async ({ page, request }) => {
  const { commit, snapshot, insert, remove } = await insertFixture(request, page, "presentation");
  const panel = page.getByRole("dialog", { name:"文字链接" });
  const address = panel.getByLabel("链接地址");
  const apply = panel.getByRole("button",{name:"应用",exact:true});
  const node = page.locator(".presentation-studio__node").first();
  try {
    await commit(() => insert("空白页面"));
    await commit(() => insert("文本框"));
    const before = await snapshot();
    await insert("链接");
    await expect(panel).toContainText("双击输入文本");
    const destination = panel.getByLabel("链接到", { exact: true });
    await destination.selectOption("#action:nextslide");
    await expect(address).toHaveCount(0);
    await destination.selectOption("");
    await expect(address).toBeVisible();
    await address.fill(source);
    await panel.getByLabel("屏幕提示").fill(tip);
    await page.keyboard.press("Escape");
    await expect(panel).toBeHidden();
    expect(await snapshot()).toEqual(before);
    await insert("链接");
    await address.fill(source);
    await panel.getByLabel("屏幕提示").fill(tip);
    const first = await commit(() => apply.click());
    expect(first.slides[0]!.nodes).toHaveLength(1);
    const anchor=node.getByRole("link",{name:"双击输入文本"});
    await expect(anchor).toHaveAttribute("title",tip);
    mark("链接到");
    await expect(panel).toHaveCount(0);
    await node.press("ControlOrMeta+k");
    await expect(address).toHaveValue(source);
    await address.fill("https://example.test/updated");
    await panel.getByLabel("屏幕提示").fill("");
    await commit(() => apply.click());
    await expect(anchor).toHaveAttribute("href","https://example.test/updated");
    await expect(anchor).toHaveAttribute("title","https://example.test/updated");
    await expect(panel).toHaveCount(0);
    await node.press("ControlOrMeta+k");
    const cleared = await commit(() => panel.getByRole("button",{name:"移除链接"}).click());
    await expect(anchor).toHaveCount(0);
    expect(cleared.slides[0]!.nodes).toHaveLength(1);
    await expect(node).toHaveText("双击输入文本");
  } finally { await remove(); }
});

test("整框链接弹窗拒绝覆盖协作者刚提交的内容", async ({ page, request, browser }, info) => {
  const { id, insert, commit, snapshot, remove } = await insertFixture(request,page,"presentation");
  const peer = await browser.newPage(actorSession(actorHeaders("design-01")));
  try {
    await commit(() => insert("空白页面"));
    await commit(() => insert("文本框"));
    expect((await request.put(api+"/"+id+"/collaborators/design-01",{data:{role:"editor"}})).ok()).toBeTruthy();
    await peer.goto("/?doc="+id+"&shared=1");
    await expect(peer.getByLabel("底部备注栏")).toBeEnabled();
    await insert("链接");
    const panel = page.getByRole("dialog",{name:"文字链接"});
    await panel.getByLabel("链接地址").fill(source);
    const before = await snapshot();
    await peer.getByLabel("底部备注栏").fill("同事的备注");
    await peer.getByLabel("底部备注栏").blur();
    await expect.poll(async () => (await snapshot()).revision).toBe(before.revision+1);
    await expect(page.getByLabel("底部备注栏")).toHaveValue("同事的备注");
    await panel.getByRole("button",{name:"应用",exact:true}).click();
    await expect(panel.getByRole("alert")).toContainText("页面或权限已变化");
    await expect(panel.getByLabel("链接地址")).toHaveValue(source);
    await info.attach("inline-link-conflict.png",{body:await page.screenshot(),contentType:"image/png"});
    const after = await snapshot();
    expect(after.revision).toBe(before.revision+1);
    expect(after.model.slides[0]!.nodes).toEqual(before.model.slides[0]!.nodes);
    expect(after.model.slides[0]!.notes).toBe("同事的备注");
  } finally { await peer.close(); await remove(); }
});
