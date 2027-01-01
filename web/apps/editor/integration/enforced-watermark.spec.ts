import { actorHeaders, actorSession } from "../e2e/support/officeIdentity.js";
import { test, expect, type APIRequestContext } from "@playwright/test";
import { execFileSync } from "node:child_process";
import { readFile } from "node:fs/promises";
import { randomUUID } from "node:crypto";
import { pdfFixture } from "../e2e/support/pdfFixture.js";

const root = "/api/artifacts";
const headers = (user: string) => (actorHeaders(user));
function pixels(bytes: Buffer, page: number) {
  return execFileSync(process.env.OO_PDFTOPPM || "pdftoppm", [
    "-f", String(page), "-l", String(page), "-scale-to","450","-singlefile","-",
  ],{input:bytes,maxBuffer:2_000_000});
}
async function verify(bytes:Buffer, pages:number) {
  expect(bytes.subarray(0,5).toString()).toBe("%PDF-");
  expect(execFileSync("pdfinfo",["-"],{input:bytes}).toString()).toMatch(new RegExp("Pages:\\s+"+pages+"\\b"));
  const { getDocument } = await import("pdfjs-dist/legacy/build/pdf.mjs");
  const task = getDocument({data:Uint8Array.from(bytes)});
  const doc = await task.promise;
  try {
    expect(doc.numPages).toBe(pages);
    expect(Object.keys((await doc.getAttachments()) ?? {})).toHaveLength(0);
    for (let n=1;n<=pages;n++) {
      const page=await doc.getPage(n);
      expect((await page.getTextContent()).items).toHaveLength(0);
      expect(await page.getAnnotations()).toHaveLength(0);
    }
  } finally {await task.destroy();}
  expect(bytes.includes(Buffer.from("/EmbeddedFile"))).toBe(false);
}
async function seed(request:APIRequestContext,id:string,kind:string) {
  const tx = randomUUID();
  const actions = kind === "presentation" ? [
    {type:"createSlide",index:0,slide:{id:"first",orderKey:"a",name:"cover"}},
    {type:"setSlideBackground",slideId:"first",background:{type:"solid",value:{type:"rgba",value:{r:35,g:110,b:180,a:255}}}},
  ] : kind === "document" ? [
    {type:"replaceBlockText",blockId:"block-1",content:{text:"First private draft",runs:[]}},
  ] : [{type:"setCell",sheetId:"sheet-1",row:0,column:0,value:"Table data"}];
  const response = await request.post(root+"/"+id+"/transactions",{
    headers:{"If-Match":'"1"',"x-transaction-id":tx},
    data:{protocolVersion:1,baseRevision:1,artifactId:id,actorId:"author",transactionId:tx,intentId:randomUUID(),origin:"local",
      commands:actions.map(payload=>({commandId:randomUUID(),typeId:kind+"."+payload.type,payload}))},
  });
  expect(response.ok(),await response.text()).toBe(true);
}

for (const [kind,format] of [["document","docx"],["spreadsheet","xlsx"],["presentation","pptx"],["whiteboard","svg"],["mindmap","svg"],["pdf","pdf"]]) {
  test("强制水印 · "+kind+" 逐角色权限、实际下载和打印",async ({request,page,browser})=>{
    const created = kind === "pdf" ? await request.post(root+"/import",{multipart:{
      file:{name:"example.pdf",mimeType:"application/pdf",buffer:pdfFixture()},
    }}) : await request.post(root,{data:{kind,title:"内部版本"}});
    expect(created.ok(),await created.text()).toBe(true);
    const {id}=await created.json();
    const url = root+"/"+id;
    const path = url+"/export/watermarkedPdf";
    try {
      if (["document","spreadsheet","presentation"].includes(kind)) await seed(request,id,kind);
      const initial = await (await request.get(url+"/security")).json();
      expect((await request.put(url+"/security",{data:{...initial,allowCopy:true,watermark:false,caption:"hidden-draft"}})).ok()).toBe(true);
      const current = await (await request.get(url+"/security")).json();
      for (const role of ["editor","viewer"]) {
        expect((await request.put(url+"/collaborators/"+role,{data:{role}})).status()).toBe(204);
      }
      const owner = await (await request.get(url+"/access")).json();
      const pages = kind==="pdf"?3:1;
      const rasters:Buffer[][] = [];
      for (const role of ["owner","editor","viewer"]) {
        const who = role==="owner"?{}:headers(role);
        const access = await (await request.get(url+"/access",{headers:who})).json();
        expect(access).toMatchObject({role,enforcedWatermark:true,watermark:role==="owner"?owner.watermark:role});
        if (role!=="owner") expect(access.security.caption).toBe("");
        for (const suffix of ["/source","/export/"+format,"/export/"+format+"?version=1"]) {
          expect((await request.get(url+suffix,{headers:who})).status(),role+suffix).toBe(403);
        }
        const result = await request.get(path,{headers:who,timeout:140000});
        if (!result.ok()) throw new Error(await result.text());
        expect(result.headers()["content-type"]).toBe("application/pdf");
        expect(result.headers()["cache-control"]).toContain("no-store");
        const bytes = await result.body();
        await verify(bytes,pages);
        const raster = Array.from({length:pages},(_,i)=>pixels(bytes,i+1));
        for (const previous of rasters) raster.forEach((image,i)=>expect(image.equals(previous[i])).toBe(false));
        rasters.push(raster);
      }
      await page.goto("/?doc="+id);
      await expect(page.locator(".space-watermark span").first()).toHaveText(owner.watermark);
      await expect(page.getByRole("button",{name:"下载水印 PDF"})).toBeVisible();
      await page.emulateMedia({media:"print"});
      await expect(page.locator("body")).toBeHidden();
      await page.emulateMedia({media:"screen"});
      if (kind==="document") {
        const downloading = page.waitForEvent("download",{timeout:120000});
        await page.getByRole("button",{name:"下载水印 PDF"}).click();
        const file=await downloading;
        await verify(await readFile(await file.path()),1);
        expect(file.suggestedFilename()).toContain("水印.pdf");
        await page.keyboard.press("ControlOrMeta+p");
        await expect(page.getByText("组织要求保留账号水印，请下载水印 PDF 后打印。")).toBeVisible();
      }
      expect((await request.put(url+"/security",{data:{...current,allowCopy:false}})).ok()).toBe(true);
      expect((await request.get(path,{headers:headers("viewer")})).status()).toBe(403);
      const peer=await browser.newPage(actorSession(headers("viewer")));
      try {
        await peer.goto("/?doc="+id+"&shared=1");
        await expect(peer.locator(".space-watermark span").first()).toHaveText("viewer");
        await expect(peer.getByRole("button",{name:"下载水印 PDF"})).toHaveCount(0);
        if (kind==="pdf") await expect(peer.locator(".pdf-paper[data-ready=true] canvas")).toBeVisible();
      } finally {await peer.close();}
      await request.delete(url+"/collaborators/editor");
      expect((await request.get(path,{headers:headers("editor")})).status()).toBe(403);
    } finally {await request.delete(url);}
  });
}

test("未确认安全设置时不打开编辑器，重试成功后显示强制水印", async ({page,request}) => {
  const created = await request.post(root,{data:{kind:"document",title:"安全设置校验"}});
  expect(created.ok()).toBeTruthy();
  const {id} = await created.json();
  const url = root + "/" + id;
  try {
    const pattern = "**/artifacts/" + id + "/access";
    await page.route(pattern, route => route.fulfill({json:{enforcedWatermark:true}}));
    await page.goto("/?doc=" + id);
    const retry = page.getByRole("button",{name:"重新核对"});
    await expect(retry).toBeVisible();
    await expect(page.locator('[contenteditable="true"]')).toHaveCount(0);
    await page.unroute(pattern);
    await retry.click();
    await expect(page.locator(".space-watermark span").first()).toBeVisible();
    await expect(page.getByRole("button",{name:"下载水印 PDF"})).toBeVisible();
  } finally { await request.delete(url); }
});

test("强制水印下普通表格的所有者也不能自动保存离线副本", async ({ page, request }) => {
  const created = await request.post(root, { data: { kind: "spreadsheet", title: "水印与离线副本" } });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const url = root + "/" + id;
  const draft = "尚未提交-" + randomUUID();
  try {
    await seed(request, id, "spreadsheet");
    const response = await request.get(url + "/snapshot");
    expect(response.status()).toBe(200);
    expect(response.headers()["x-office-offline-copy"]).toBe("deny");
    await page.goto("/?doc=" + id);
    await expect(page.locator(".space-watermark span").first()).toBeVisible();
    const cell = page.locator('[data-cell="0:0"]');
    await expect(cell).toHaveText("Table data");
    await expect(page.getByText("不保存离线副本", { exact: true })).toBeVisible();
    await cell.dblclick();
    await page.locator("input.ss-grid__editor").fill(draft);
    const result = await page.evaluate(id => ({
      stored: JSON.stringify([localStorage, sessionStorage]),
      marker: localStorage.getItem("oo.offlineOwner." + id),
    }), id);
    expect(result.marker).toBeNull();
    expect(result.stored.includes("Table data")).toBe(false);
    expect(result.stored.includes(draft)).toBe(false);
    await page.locator("input.ss-grid__editor").press("Escape");
  } finally { await request.delete(url); }
});
