import { expect, test, type Locator, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { PresentationDeck } from "@open-office/schema/artifact";
import { insertFixture } from "../support/insertFixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

// Every source cell is distinct. Cropping the wrong edge before a flip cannot
// pass this check even when the frame and the saved percentages look right.
const palette = ["#b42e54","#ec9742","#fee173","#bdd45e","#512e93","#1f5496","#168ba8","#1daf83",
  "#e87c7b","#cc495f","#853f8f","#5544ba","#1e344b","#2d607c","#7e9fb1","#bcc3d0"];
async function fixture(page: Page) {
  const png = await page.evaluate(colors => {
    const canvas = document.createElement("canvas");
    canvas.width = 400;
    canvas.height = 240;
    const ctx = canvas.getContext("2d")!;
    colors.forEach((color,index) => {
      ctx.fillStyle = color;
      ctx.fillRect((index % 4) * 100, Math.floor(index / 4) * 60, 100, 60);
    });
    return canvas.toDataURL().split(",")[1]!;
  }, palette);
  return { name: "色卡.png", mimeType: "image/png", buffer: Buffer.from(png,"base64") };
}

const mark = (label:string) => checkedControl("幻灯片","图片设置",label);
const field = (page:Page, edge:string) => page.getByLabel(edge + "裁剪百分比",{exact:true});
const nodeOf = (deck: PresentationDeck) => deck.slides[0]!.nodes[0]!;
const frame = (page:Page) => page.locator(".presentation-studio__stage .presentation-studio__image-frame");

async function assertColors(page:Page, bytes:Buffer, deck?: PresentationDeck) {
  const t = deck && nodeOf(deck).transform;
  const box = deck && t ? [t.x / deck.pageSpec.width, t.y / deck.pageSpec.height, t.width / deck.pageSpec.width, t.height / deck.pageSpec.height] as const : [0,0,1,1] as const;
  const colors = await page.evaluate(async ({ src, box }) => {
    const image = new Image();
    image.src = src;
    await image.decode();
    const canvas = document.createElement("canvas");
    const w = canvas.width = image.naturalWidth;
    const h = canvas.height = image.naturalHeight;
    const ctx = canvas.getContext("2d")!;
    ctx.drawImage(image,0,0);
    // In the short desktop layout the caption covers the lower 22px of a
    // 60px frame. Sample inside the second row, above the caption overlay.
    const lowerRow = h >= 48 && h <= 70 ? 0.57 : 0.65;
    return [0.22,lowerRow].flatMap(y => [1/6,0.5,5/6].map(x => {
      const px = ctx.getImageData((box[0] + box[2] * x) * w, (box[1] + box[3] * y) * h, 1,1).data;
      return "#" + [...px.slice(0,3)].map(v => v.toString(16).padStart(2,"0")).join("");
    }));
  },{src:"data:image/png;base64,"+bytes.toString("base64"),box});
  const expected = [11,10,9,7,6,5].map(i=>palette[i]!);
  expect(colors).toEqual(expected);
}

test("图片裁剪、翻转和题注一次保存，预览、放映、PNG、HTML、PPTX 与恢复原图", async ({page,request,context},info)=>{
  const {id,button,insert,commit,snapshot,remove} = await insertFixture(request,page,"presentation");
  const api="http://127.0.0.1:8788/api/artifacts/";
  const apply=button("应用图片设置"), cancel=button("取消修改");
  const settings=page.getByRole("region",{name:"图片设置",exact:true});
  const toolbar=page.getByRole("toolbar",{name:"图片工具栏"});
  const download=async (target:Locator)=>{
    const pending=page.waitForEvent("download");
    await target.click();
    return readFile(await (await pending).path());
  };
  const attach=async(name:string,body:Buffer,contentType="image/png")=>info.attach(name,{body,contentType});
  try {
    const original=await fixture(page);
    await attach("original.png",original.buffer);
    await commit(()=>insert("空白页面"));
    const start=await commit(async()=>{
      const picker=page.waitForEvent("filechooser");
      await insert("图片");
      await (await picker).setFiles(original);
    });
    expect(start.assets[0]).toMatchObject({width:400,height:240});
    expect(nodeOf(start).transform).toMatchObject({width:4_000_000,height:2_400_000});
    const initial=await snapshot();
    expect(await download(toolbar.getByRole("link",{name:"下载原始图片"}))).toEqual(original.buffer);
    checkedControl("幻灯片","图片操作栏","下载原始图片");
    await button("图片设置").click();
    await expect(settings).toBeVisible();
    checkedControl("幻灯片","图片操作栏","图片设置");
    for(const control of [apply,cancel]){
      await expect(control).toBeDisabled();
      await control.evaluate((el:HTMLButtonElement)=>el.click());
      expect(await snapshot()).toEqual(initial);
      checkedGuard("幻灯片","图片设置",await control.innerText());
    }
    await field(page,"左侧").fill("");
    await expect(settings.getByRole("alert")).toBeVisible();
    await field(page,"左侧").fill("80");
    await field(page,"右侧").fill("20");
    await expect(apply).toBeDisabled();
    await cancel.click();
    await expect(field(page,"左侧")).toHaveValue("0");
    await expect(field(page,"右侧")).toHaveValue("0");
    mark("取消修改");
    await field(page,"左侧").fill("25");
    await field(page,"右侧").fill("0");
    await field(page,"顶部").fill("25");
    await field(page,"底部").fill("25");
    await settings.getByText("水平翻转",{exact:true}).click();
    await settings.getByText("垂直翻转",{exact:true}).click();
    await expect(field(page,"右侧")).toHaveValue("25");
    await expect(field(page,"左侧")).toHaveValue("0");
    await settings.getByLabel("题注").fill('四季 <图> & "色卡"');
    expect(await snapshot()).toEqual(initial);
    await attach("crop-preview.png",await page.screenshot());
    const saved=await commit(()=>apply.click());
    const image=nodeOf(saved);
    expect(image.kind).toMatchObject({type:"image",data:{flipH:true,flipV:true,caption:'四季 <图> & "色卡"',crop:{left:0.25,top:0.25,right:0,bottom:0.25}}});
    expect(image.transform).toEqual({...nodeOf(start).transform,width:3_000_000,height:1_200_000,x:nodeOf(start).transform.x,y:nodeOf(start).transform.y+600_000});
    for(const name of ["应用图片设置","水平翻转","垂直翻转","题注","左侧裁剪百分比","右侧裁剪百分比","顶部裁剪百分比","底部裁剪百分比"]) mark(name);
    await expect(button("恢复原图")).toBeEnabled();
    expect(await download(settings.getByRole("link",{name:"下载原始图片"}))).toEqual(original.buffer);
    mark("下载原始图片");
    await button("关闭对象检查器").click();
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    expect(nodeOf(await commit(()=>button("撤销").click()))).toEqual(nodeOf(start));
    expect(nodeOf(await commit(()=>button("重做").click()))).toEqual(image);
    await page.reload();
    await expect(frame(page).locator("img")).toHaveAttribute("alt",'四季 <图> & "色卡"');
    // Reopening creates a new presence session. Exclude the previous cursor tint from pixel sampling.
    await attach("stage.png",await frame(page).screenshot({ style: ".presentation-studio__presence-layer { visibility:hidden }" }));
    await assertColors(page,await frame(page).screenshot({ style: ".presentation-studio__presence-layer { visibility:hidden }" }));
    const thumb=page.locator(".presentation-studio__thumbnail .presentation-studio__image-frame");
    await expect(thumb).toBeVisible();
    await assertColors(page,await thumb.screenshot());
    await page.getByRole("tab",{name:"放映",exact:true}).click();
    await button("从头播放").click();
    const show=page.locator(".presentation-playback__slide .presentation-studio__image-frame");
    await expect(show).toBeVisible();
    await assertColors(page,await show.screenshot());
    await attach("playback.png",await page.screenshot());
    await page.keyboard.press("Escape");
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    await page.emulateMedia({media:"print"});
    await page.evaluate(()=>window.dispatchEvent(new Event("beforeprint")));
    const print=page.locator(".presentation-print .presentation-studio__image-frame");
    await expect(print).toBeVisible();
    await assertColors(page,await print.screenshot());
    await attach("print.pdf",await page.pdf({preferCSSPageSize:true,printBackground:true}),"application/pdf");
    await page.evaluate(()=>window.dispatchEvent(new Event("afterprint")));
    await page.emulateMedia({media:"screen"});
    const png=await download(button("生成图片"));
    await attach("slide.png",png);
    await assertColors(page,png,saved);
    const html=await download(button("导出HTML"));
    await attach("slide.html",html,"text/html");
    expect(html.toString()).toContain("data:image/png;base64,"+original.buffer.toString("base64"));
    const handout=await context.newPage();
    await handout.setContent(html.toString());
    await assertColors(page,await handout.locator(".slide-stage img").locator("xpath=../..").screenshot());
    await handout.close();
    const pptx=await download(page.getByRole("link",{name:"下载 PPTX",exact:true}));
    const file={name:"slide.pptx",mimeType:"application/vnd.openxmlformats-officedocument.presentationml.presentation",buffer:pptx};
    await attach(file.name,pptx,file.mimeType);
    const imported=await request.post(api+"import",{multipart:{file}});
    expect(imported.status(),await imported.text()).toBe(201);
    const artifactId=(await imported.json()).id;
    try {
      const restored=(await (await request.get(api+artifactId+"/snapshot")).json()).artifact.payload.data as PresentationDeck;
      expect(nodeOf(restored).transform).toEqual(image.transform);
      expect(nodeOf(restored).kind).toEqual({...image.kind,data:{...image.kind.data,assetId:restored.assets[0]!.assetId}});
      await page.goto("/?doc="+artifactId);
      await assertColors(page,await frame(page).screenshot({ style: ".presentation-studio__presence-layer { visibility:hidden }" }));
      await frame(page).click();
      await button("图片设置").click();
      await expect(field(page,"右侧")).toHaveValue("25");
    } finally {await deleteFixture(request,{artifactId,revision:1});}
    await page.goto("/?doc="+id);
    await frame(page).click();
    await button("图片设置").click();
    const restored=nodeOf(await commit(()=>button("恢复原图").click()));
    expect(restored.transform).toEqual(nodeOf(start).transform);
    expect(restored.kind).toMatchObject({data:{flipH:false,flipV:false,crop:{left:0,right:0,top:0,bottom:0},assetId:start.assets[0]!.assetId}});
    mark("恢复原图");
    await button("关闭对象检查器").click();
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    expect(nodeOf(await commit(()=>button("撤销").click()))).toEqual(image);
  } finally {await remove();}
});

test("八个裁剪手柄、移动、键盘和三种居中比例可取消，翻转后再次裁剪、替换与恢复",async ({page,request}, info)=>{
  const {button,insert,commit,snapshot,remove} = await insertFixture(request,page,"presentation");
  const panel=page.getByRole("region",{name:"图片设置",exact:true});
  const apply=button("应用图片设置");
  const reset=button("重置裁剪");
  const move=async (label:string,dx:number,dy:number)=>{
    const handle=button(label);
    await handle.scrollIntoViewIfNeeded();
    const box=await handle.boundingBox();
    const source=await panel.locator(".ppt-crop-source").boundingBox();
    const x=box!.x+box!.width/2, y=box!.y+box!.height/2;
    await page.mouse.move(x,y);
    await page.mouse.down();
    await page.mouse.move(x+source!.width*dx,y+source!.height*dy,{steps:5});
    await page.mouse.up();
  };
  const values=async()=>Promise.all(["左侧","顶部","右侧","底部"].map(async edge=> Number(await field(page,edge).inputValue())));
  try {
    const original=await fixture(page);
    await commit(()=>insert("空白页面"));
    const initial=await commit(async()=>{
      const pending=page.waitForEvent("filechooser");
      await insert("图片");
      await (await pending).setFiles(original);
    });
    await button("图片设置").click();
    const before=await snapshot();
    for(const [suffix,x,y] of [["左边",1,0],["上边",0,1],["右边",-1,0],["下边",0,-1],["左上角",1,1],["右上角",-1,1],["右下角",-1,-1],["左下角",1,-1]] as const){
      await reset.click();
      const label="裁剪"+suffix;
      await move(label,x*.1,y*.1);
      const actual=await values();
      [x>0,y>0,x<0,y<0].forEach((changed,i)=>expect(Math.abs(actual[i]!-(changed?10:0)),label).toBeLessThan(.85));
      mark(label);
    }
    await reset.click();
    expect(await values()).toEqual([0,0,0,0]);
    await expect(apply).toBeDisabled();
    mark("重置裁剪");
    for(const [label,expected] of [["1:1",[20,0,20,0]],["4:3",[10,0,10,0]],["16:9",[0,3.125,0,3.125]]] as const){
      await button("裁剪为 "+label).click();
      expect(await values()).toEqual(expected);
      mark("裁剪为 "+label);
    }
    await button("裁剪为 1:1").click();
    await move("移动裁剪框",.1,0);
    const [left,,right]=await values();
    expect(Math.abs(left!-30)).toBeLessThan(1);
    expect(left!+right!).toBeCloseTo(40);
    await button("移动裁剪框").press("Shift+ArrowLeft");
    expect((await values())[0]).toBeCloseTo(left!-10,2);
    mark("移动裁剪框");
    await button("取消修改").click();
    expect(await snapshot()).toEqual(before);
    await button("裁剪为 1:1").click();
    await panel.getByText("水平翻转",{exact:true}).click();
    const square=await commit(()=>apply.click());
    expect(nodeOf(square).transform).toMatchObject({width:2_400_000,height:2_400_000});
    await expect(apply).toBeDisabled();
    await button("裁剪左边").press("Shift+ArrowRight");
    expect(await values()).toEqual([30,0,20,0]);
    const twice=await commit(()=>apply.click());
    const node=nodeOf(twice);
    expect(node.kind).toMatchObject({data:{crop:{left:.2,right:.3},flipH:true}});
    expect(node.transform.x).toEqual(nodeOf(square).transform.x+400_000);
    expect(node.transform.width).toBe(2_000_000);
    await expect(apply).toBeDisabled();
    const {mediaPng}=await import("../support/mediaFixture.js");
    const replacement=await commit(async()=>{
      const pending=page.waitForEvent("filechooser");
      await button("替换图片").click();
      await (await pending).setFiles({name:"替换.png",mimeType:"image/png",buffer:mediaPng});
    });
    expect(replacement.assets).toHaveLength(2);
    expect(replacement.slides[0]!.nodes).toHaveLength(1);
    const current=nodeOf(replacement);
    expect(current.id).toEqual(node.id);
    expect(current.transform).toEqual(node.transform);
    expect(current.kind).toMatchObject({data:{crop:{left:.2,right:.3},flipH:true,assetId:replacement.assets[1]!.assetId,originalAssetId:initial.assets[0]!.assetId}});
    await expect.poll(()=>frame(page).locator("img").evaluate((img:HTMLImageElement)=>img.naturalWidth)).toBe(120);
    mark("替换图片");
    await page.reload();
    await frame(page).click();
    await button("图片设置").click();
    const pending=page.waitForEvent("download");
    await panel.getByRole("link",{name:"下载原始图片"}).click();
    expect(await readFile(await (await pending).path())).toEqual(original.buffer);
    await info.attach("replace.png",{body:await page.screenshot(),contentType:"image/png"});
    const restored=nodeOf(await commit(()=>button("恢复原图").click()));
    expect(restored.kind).toEqual(nodeOf(initial).kind);
    expect(restored.transform).toEqual(nodeOf(initial).transform);
    await expect.poll(()=>frame(page).locator("img").evaluate((img:HTMLImageElement)=>img.naturalWidth)).toBe(400);
    await button("关闭对象检查器").click();
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    expect(nodeOf(await commit(()=>button("撤销").click()))).toEqual(current);
    expect(nodeOf(await commit(()=>button("撤销").click()))).toEqual(node);
  }finally{await remove();}
});
