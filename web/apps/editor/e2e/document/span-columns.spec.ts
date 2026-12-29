import { expect, test, type Page } from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";
import { seedTable } from "./table-fixture.js";

async function verifyPrint(page: Page, chart = false) {
  await page.evaluate(() => { window.print = () => { document.documentElement.dataset.printed = "yes"; }; });
  await page.getByRole("dialog",{name:"分页预览"}).getByRole("button",{name:"打印 / 另存 PDF"}).click();
  await expect(page.locator("html")).toHaveAttribute("data-printed","yes");
  await page.emulateMedia({media:"print"});
  try {
    const paper = page.locator("#document-preview-print .document-preview__paper");
    await expect(paper).toHaveCount(1);
    const band = paper.locator('[data-column-layout="single"]');
    await expect(band).toHaveCount(1);
    if (chart) {
      const image = band.locator("img");
      await expect.poll(() => image.evaluate((img: HTMLImageElement) => img.naturalWidth)).toBeGreaterThan(0);
      expect((await image.boundingBox())!.width).toBeGreaterThan((await band.boundingBox())!.width*0.6);
    } else await expect(band.locator("td")).toHaveCount(4);
    const pdf = await page.pdf({printBackground:true,preferCSSPageSize:true});
    await test.info().attach("columns.pdf",{body:pdf,contentType:"application/pdf"});
    const {getDocument, OPS} = await import("pdfjs-dist/legacy/build/pdf.mjs");
    const task = getDocument({data:new Uint8Array(pdf),useSystemFonts:true});
    try {
      const doc = await task.promise;
      expect(doc.numPages).toBe(1);
      const output = await doc.getPage(1);
      const text = (await output.getTextContent()).items.map(item => "str" in item ? item.str : "")
        .join("").normalize("NFKC").replace(/\s/gu,"");
      if (chart) {
        expect(text).toContain("季度销售额");
        expect((await output.getOperatorList()).fnArray).toContain(OPS.paintImageXObject);
      } else expect(text).toContain("前文abcdabcdotherother后文");
    } finally { await task.destroy(); }
  } finally { await page.emulateMedia({media:"screen"}); }
}

const base = "http://127.0.0.1:8788/api/artifacts/";
for (const columns of ["two", {custom:{widths:[35,65,0],gapTwips:360,separator:true}}] as const)
test((columns === "two" ? "两栏" : "不等宽分栏") + "中让表格跨栏显示，保留前后正文，分页、预览、DOCX 往返与撤销", async ({ page, request }) => {
  const file = await createDocumentFixture(request, "通栏表格");
  const id = file.artifactId;
  const read = async (key = id) => {
    const res = await request.get(base + key + "/snapshot");
    const {revision, payload} = ((await res.json()) as SnapshotEnvelope).artifact;
    if (payload.kind !== "document") throw new Error("文档类型错误");
    return {revision, model: payload.data};
  };
  const tab = (name: string) => page.getByRole("tab",{name,exact:true}).click();
  const click = (name: string) => page.locator(".doc-ribbon__card").getByRole("button",{name,exact:true}).click();
  const slots = page.locator(".block-editor__stage [data-virtual-block-id]");
  let imported = "";
  try {
    await seedTable(request,id);
    const {revision, model} = await read();
    const transactionId = crypto.randomUUID();
    const first = model.blocks.find(b => b.id === model.root[0])!;
    const commands = [
      {type:"replaceBlockText", blockId:first.id, content:{text:"前文",runs:[]}},
      {type:"insertBlock", index:2, block:{...first,id:"after",content:{text:"后文",runs:[]}}},
      {type:"setPageAppearance", appearance:{columns, shading:"#FFFFFF",watermark:null}},
    ];
    const seed = await request.post(base + id + "/transactions", {
      headers: {"if-match": '"' + revision + '"', "x-transaction-id":transactionId},
      data: {protocolVersion:1, transactionId, intentId:transactionId, artifactId:id, actorId:"columns",
        baseRevision:revision, origin:"local", commands: commands.map(payload =>
          ({commandId:crypto.randomUUID(), typeId:"document."+payload.type, payload}))},
    });
    expect(seed.ok(),await seed.text()).toBeTruthy();
    const before = await read();
    await openDocument(page,id);
    await slots.nth(1).locator("td").first().click();
    await tab("页面");
    await click("分栏");
    await page.getByRole("menuitem",{name:"所选图表跨栏显示"}).click();
    await expect.poll(async () => (await read()).revision).toBe(before.revision + 1);
    const sections = (await read()).model.pageSemantics.sections;
    expect(sections.map(s=>[s.startBlockId,s.columns,s.breakType])).toEqual([
      [first.id,undefined,undefined],["table","single","continuous"],["after",undefined,"continuous"],
    ]);
    const checkWidth = async () => {
      await expect(slots).toHaveCount(3);
      await expect.poll(() => slots.evaluateAll(nodes => {
        const [a,b,c] = nodes.map(node => node.getBoundingClientRect());
        return b.width > a.width*1.9 && b.width > c.width*1.9 && b.top >= a.bottom-1 && c.top >= b.bottom-1;
      })).toBe(true);
    };
    await checkWidth();
    await page.reload();
    await checkWidth();
    await tab("视图");
    await click("分页视图");
    await expect(page.locator(".block-editor__stage")).toHaveAttribute("data-sheet-count","1");
    await checkWidth();
    if (columns !== "two") {
      const lines = page.locator(".editable-pages__column-line");
      await expect(lines).toHaveCount(2);
      const rect = (await slots.nth(1).boundingBox())!;
      const top = (await lines.first().boundingBox())!;
      expect(Math.abs(top.y + top.height - rect.y)).toBeLessThan(1);
      expect(Math.abs((await lines.last().boundingBox())!.y - rect.y - rect.height)).toBeLessThan(1);
    }
    await click("分页预览");
    const preview = page.getByRole("dialog",{name:"分页预览"});
    await expect(preview.getByRole("status")).toHaveText("第 1 / 1 页");
    const grids = preview.locator(".document-preview__paper .page-column-grid");
    await expect(grids).toHaveCount(3);
    await expect(grids.nth(0)).toContainText("前文");
    await expect(grids.nth(1)).toHaveAttribute("data-column-layout","single");
    await expect(grids.nth(1).locator("td")).toHaveCount(4);
    await expect(grids.nth(2)).toContainText("后文");
    await verifyPrint(page);
    await preview.getByRole("button",{name:"关闭",exact:true}).click();
    const download = await request.get(base+id+"/export/docx");
    expect(download.ok()).toBeTruthy();
    const buffer = await download.body();
    await test.info().attach("span.docx",{body:buffer,contentType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document"});
    const upload = await request.post(base+"import",{multipart:{file:{name:"span.docx",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",buffer}}});
    expect(upload.ok(),await upload.text()).toBeTruthy();
    imported = (await upload.json()).id;
    const result = (await read(imported)).model;
    const {appearance,sections:back} = result.pageSemantics;
    expect(back.map(s => [s.columns ?? appearance?.columns ?? "single",s.breakType])).toEqual([
      [columns,undefined],["single","continuous"],[columns,"continuous"],
    ]);
    expect(result.blocks.find(b => b.id === back[1]!.startBlockId)?.kind.type).toBe("table");
    await tab("开始");
    await click("撤销");
    await expect.poll(read).toEqual({model:before.model,revision:before.revision+2});
  } finally {
    if (imported) await request.delete(base+imported);
    await deleteFixture(request,file);
  }
});

test("数据图表从三栏切换至通栏，保存重开、分页预览及撤销", async ({page,request}) => {
  const file = await createDocumentFixture(request, "跨栏图表");
  const tab = (name: string) => page.getByRole("tab",{name,exact:true}).click();
  const click = (name: string) => page.locator(".doc-ribbon__card").getByRole("button",{name,exact:true}).click();
  const choose = (name: string) => page.getByRole("menuitem",{name,exact:true}).click();
  try {
    await openDocument(page,file.artifactId);
    await page.locator(".block-row__content").first().click();
    await page.keyboard.insertText("季度销售额");
    await click("插件");
    await choose("数据图表");
    const chart = page.getByRole("dialog",{name:"数据图表",exact:true});
    await chart.getByLabel("图表标题",{exact:true}).fill("季度销售额");
    await chart.getByLabel("图表数据",{exact:true}).fill("一月\t42\n二月\t73\n三月\t51");
    await chart.getByRole("button",{name:"生成预览"}).click();
    await chart.getByRole("button",{name:"插入文档"}).click();
    const image = page.locator(".block-image img");
    await expect(image).toBeVisible();
    await tab("页面");
    await click("分栏");
    await choose("三栏排布");
    const width = () => image.evaluate(node => node.getBoundingClientRect().width);
    await expect(page.locator(".block-editor__page")).toHaveAttribute("data-columns","3");
    const narrow = await width();
    expect(narrow).toBeGreaterThan(30);
    await image.click();
    await tab("页面");
    await click("分栏");
    await choose("所选图表跨栏显示");
    await expect.poll(width).toBeGreaterThan(2*narrow);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await page.reload();
    await expect.poll(width).toBeGreaterThan(2*narrow);
    await tab("视图");
    await click("分页视图");
    await expect.poll(width).toBeGreaterThan(2*narrow);
    await click("分页预览");
    const preview = page.getByRole("dialog",{name:"分页预览"});
    const graphic = preview.locator('.document-preview__paper [data-column-layout="single"] img');
    await expect(graphic).toHaveCount(1);
    await expect.poll(() => graphic.evaluate(el => el.getBoundingClientRect().width)).toBeGreaterThan(1.5*narrow);
    await verifyPrint(page,true);
    await preview.getByRole("button",{name:"关闭",exact:true}).click();
    await tab("开始");
    await click("撤销");
    await expect.poll(width).toBeLessThan(1.5*narrow);
    await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
  } finally {
    await deleteFixture(request,file);
  }
});
