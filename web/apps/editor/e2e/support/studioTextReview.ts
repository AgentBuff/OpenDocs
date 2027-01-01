import { expect, test, type APIRequestContext, type Page } from "@playwright/test";

export const textCases = [
  { kind:"document", label:"文档", field:"replacement", title:"改写选中的文字" },
  { kind:"presentation", label:"演示", field:"notes", title:"改写当前页演讲者备注" },
  { kind:"whiteboard", label:"白板", field:"text", title:"改写选中便签的文字" },
] as const;
type Sample = typeof textCases[number];
export const original = "计划待定";
export const replacement = "周五完成验收";
const prefix = "计划待定 😀 ";
const suffix = "。";

export async function selectSample(office:Page,request:APIRequestContext,id:string,url:string,sample:Sample) {
  await office.goto("/?doc=" + id);
  const version = async () => (await (await request.get(url)).json()).version;
  if (sample.kind === "document") {
    const block = office.locator(".block-row__content").first();
    await block.fill(prefix + original + suffix);
    await expect.poll(version, { timeout:10000 }).toBe(2);
    await block.evaluate((element, [from,to]) => {
      const node = document.createTreeWalker(element, NodeFilter.SHOW_TEXT).nextNode()!;
      window.getSelection()?.setBaseAndExtent(node,from,node,to);
    },[prefix.length,prefix.length + original.length]);
    expect(await office.evaluate(()=>window.getSelection()?.toString())).toBe(original);
  } else if (sample.kind === "presentation") {
    await office.getByRole("button",{ name:"创建首张幻灯片" }).click();
    const notes = office.getByLabel("底部备注栏");
    await notes.fill(original);
    await notes.blur();
    await expect.poll(version).toBe(3);
  } else {
    await office.getByRole("button",{name:"便签 (N)",exact:true}).click();
    await office.getByRole("button",{name:"便签颜色 薄荷绿",exact:true}).click();
    const note = office.getByLabel("便签文字");
    await note.fill(original);
    await note.blur();
    await expect.poll(version).toBe(3);
    await office.locator("[data-element-id]").first().click();
  }
}

export async function verifyTextReview(office:Page,studio:Page,request:APIRequestContext,url:string,sample:Sample) {
  const version = async () => (await (await request.get(url)).json()).version as number;
  const before = await version();
  const check = async (text:string) => {
    if (sample.kind === "document") await expect(office.locator(".block-row__content").first()).toHaveText(prefix+text+suffix);
    if (sample.kind === "presentation") await expect(office.getByLabel("底部备注栏")).toHaveValue(text);
    if (sample.kind === "whiteboard") {
      await expect(office.locator("[data-element-id]").first()).toContainText(text);
      const {artifact} = await (await request.get(url+"/snapshot")).json();
      expect(artifact.payload.data.elements[0].attrs).toMatchObject({ text,fill:"#d3f9d8" });
    }
  };
  await studio.getByRole("button",{name:"发送到"+sample.label+"预览"}).click();
  await office.bringToFront();
  const preview=office.getByRole("complementary",{name:"Studio "+sample.label+"修改预览"});
  await expect(preview).toContainText(original,{timeout:10000});
  await expect(preview).toContainText(replacement);
  if (sample.kind === "document") {
    await office.reload();
    await expect(preview).toContainText("第 8–11 字");
    expect(await office.evaluate(()=>window.getSelection()?.toString())).not.toBe(original);
  }
  await preview.getByRole("button",{name:"定位原文"}).click();
  if (sample.kind === "document") {
    await expect.poll(()=>office.evaluate(()=>window.getSelection()?.toString())).toBe(original);
    expect(await office.evaluate(()=>window.getSelection()?.anchorOffset)).toBe(prefix.length);
  }
  await check(original);
  expect(await version()).toBe(before);
  await expect(studio.getByText("原画布已采纳")).toHaveCount(0);
  await test.info().attach(sample.kind+".png",{body:await office.screenshot({path:process.env.OO_MAP_EVIDENCE ? process.env.OO_MAP_EVIDENCE+"-"+sample.kind+".png" : undefined}), contentType:"image/png"});
  const desktop = office.viewportSize()!;
  await office.setViewportSize({ width:320, height:800 });
  await expect(preview).toBeInViewport({ratio:1});
  for (const button of await preview.getByRole("button").all()) await expect(button).toBeInViewport({ratio:1});
  await office.setViewportSize(desktop);
  const [receipt] = await Promise.all([
    office.waitForResponse(r=>r.url().endsWith("/accept") && r.url().includes("/agent-proposals/")),
    preview.getByRole("button",{name:"确认并保存"}).click(),
  ]);
  expect(receipt.status(),await receipt.text()).toBe(200);
  expect(await receipt.json()).toMatchObject({status:"accepted",revision:before+1});
  await expect(preview).toHaveCount(0);
  await expect(studio.getByText("原画布已采纳")).toBeVisible({timeout:10000});
  await check(replacement);
  await office.reload();
  await check(replacement);
  expect(await version()).toBe(before+1);
  for (const [button,delta,value] of [["撤销",2,original],["重做",3,replacement]] as const) {
    await office.getByRole("button",{name:button,exact:true}).first().click();
    await expect.poll(version).toBe(before+delta);
    await check(value);
  }
}
