import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { sheetSession } from "../support/sheetIdentity.js";

const api = "http://127.0.0.1:8788/api/artifacts/";
const dialog = (page: Page) => page.getByRole("dialog", {name:"设置单元格格式"});
async function open(page: Page) {
  await page.keyboard.press("Control+1");
  await expect(dialog(page)).toBeVisible();
  return dialog(page);
}

test("常规对齐按计算结果类型显示，再次单击手动对齐恢复自动", async ({page, sheet, request}) => {
  const { cell, write, click } = sheet;
  await write("1234.5");
  await expect(cell()).toHaveCSS("text-align","right");
  await click("左对齐");
  await expect(cell()).toHaveCSS("text-align","left");
  await click("左对齐");
  await expect(cell()).toHaveCSS("text-align","right");
  for (const [i, [input,align]] of [
    ["0012","left"], ["=A1/2","right"], ['="123"',"left"], ["=1=1","center"], ["=1/0","center"],
  ].entries()) {
    await write(input,i+1);
    await expect(cell(i+1)).toHaveCSS("text-align",align);
  }
  await expect(cell(1)).toHaveText("0012");
  const html = await (await request.get(api+sheet.id+"/export/html")).text();
  expect(html).toContain('text-align:right">617.25');
  expect(html).toContain('text-align:center">TRUE');
  const before = await sheet.read();
  await cell().click();
  const d = await open(page);
  await d.getByLabel("数字格式").selectOption("货币");
  await page.keyboard.press("Escape");
  await expect(d).toHaveCount(0);
  expect(await sheet.read()).toEqual(before);
});

test("混合选区仅更改对齐，组合设置一次撤销，Excel 严格回读保留原值与格式", async ({page, sheet, request},info) => {
  const { cell, write, click, commit, select } = sheet;
  await write("1234.56789");
  await click("加粗");
  await click("货币");
  await write("=A1/2",1);
  await click("斜体");
  await select(0,0,1,0);
  const d = await open(page);
  const tab = (name:string) => d.getByRole("button",{name,exact:true}).click();
  await tab("对齐");
  await d.getByLabel("水平对齐").selectOption("center");
  const mixed = await commit(() => tab("确定"));
  expect(mixed.cells[0]).toMatchObject({style:{numberFormat:"¥#,##0.00",font:{bold:true},alignment:{horizontal:"center"}}});
  expect(mixed.cells[1]).toMatchObject({style:{numberFormat:null,font:{italic:true,bold:false},alignment:{horizontal:"center"}}});
  await expect(cell()).toHaveText("¥1,234.57");
  await select(0,0,1,0);
  await open(page);
  await d.getByLabel("小数位数").fill("3");
  await d.getByLabel("货币符号").selectOption("€");
  await expect(d.getByLabel("格式预览")).toHaveText("€1,234.568");
  await d.screenshot({path:info.outputPath("format.png")});
  await tab("字体");
  await d.getByLabel("下划线").check();
  await tab("填充");
  await d.getByRole("button",{name:"填充 #dcecff"}).click();
  await tab("边框");
  await d.getByLabel("框线位置").selectOption("outer");
  await d.getByLabel("线型").selectOption("double");
  const saved = await commit(() => tab("确定"));
  expect(saved.cells[0]).toMatchObject({value:1234.56789,style:{font:{bold:true,underline:true},borders:{top:{style:"double"},bottom:null}}});
  expect(saved.cells[1]).toMatchObject({formula:"=A1/2",style:{font:{italic:true,underline:true},borders:{bottom:{style:"double"},top:null}}});
  expect(await click("撤销")).toEqual(mixed);
  await expect(cell()).toHaveText("¥1,234.57");
  await click("重做");
  const verify = async () => {
    await expect(cell()).toHaveText("€1,234.568");
    await expect(cell(1)).toHaveText("€617.284");
    await expect(cell(1)).toHaveCSS("text-align","center");
    await expect(cell(1)).toHaveCSS("border-bottom-style","double");
    await expect(cell(1)).toHaveCSS("background-color","rgb(220, 236, 255)");
  };
  await verify();
  await page.reload();
  await verify();
  const download = await request.get(api+sheet.id+"/export/xlsx");
  expect(download.ok()).toBeTruthy();
  const result = await request.post(api+"import",{multipart:{mode:"strict",file:{
    name:"格式.xlsx",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    buffer:await download.body(),
  }}});
  expect(result.ok(), await result.text()).toBeTruthy();
  const {id} = await result.json();
  try {
    await page.goto("/?doc="+id);
    await verify();
  } finally { await request.delete(api+id); }
});

test("右键、数字菜单和窄屏支持补零、累计时长及文本，拦截未支持的格式代码", async ({page,sheet},info) => {
  const {cell, write, commit} = sheet;
  await write("37");
  await cell().click({button:"right"});
  await page.getByRole("menuitem",{name:/设置单元格格式/}).click();
  const d = dialog(page);
  const apply = () => commit(() => d.getByRole("button",{name:"确定"}).click());
  await d.getByLabel("数字格式").selectOption("自定义");
  await d.getByLabel("格式代码").fill("0.0.0");
  await expect(d.getByRole("button",{name:"确定"})).toBeDisabled();
  await d.getByLabel("格式代码").fill("000000");
  await apply();
  await expect(cell()).toHaveText("000037");
  await write("1.5",1);
  await sheet.button("数字格式").click();
  await sheet.option("更多数字格式…").click();
  await d.getByLabel("数字格式").selectOption("日期和时间");
  await d.getByLabel("日期时间格式").selectOption("[h]:mm:ss");
  await apply();
  await expect(cell(1)).toHaveText("36:00:00");
  await page.setViewportSize({width:390,height:650});
  await cell(2).click();
  await open(page);
  await d.getByLabel("数字格式").selectOption("文本");
  await d.screenshot({path:info.outputPath("compact.png")});
  expect(await d.evaluate(el=>el.scrollWidth <= el.clientWidth)).toBeTruthy();
  await apply();
  await write("=1+2",2);
  await expect(cell(2)).toHaveText("=1+2");
  expect((await sheet.read()).sheet.cells[2]).toMatchObject({value:"=1+2",style:{numberFormat:"@"}});
});

test("收回员工行权限后关闭已打开的格式预览，其他行不能预览",async ({browser,request,sheet})=>{
  const url=api+sheet.id;
  await sheet.write("Mine");
  await sheet.write("PrivateOther",1);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).ok()).toBeTruthy();
  const assign = (allowed:boolean) => request.patch(url+"/spreadsheet-protections",{data:{
    expectedVersion:allowed?0:1,expectedRevision:3,sheetId:"sheet-1",column:0,enabled:true,wholeRow:true,
    assignments:allowed?[{row:0,userId:"writer"}]:[],
  }});
  expect((await assign(true)).ok()).toBeTruthy();
  const peer=await browser.newPage(sheetSession("writer"));
  try {
    await peer.goto("/?doc="+sheet.id);
    const other=peer.locator('[data-cell="1:0"]');
    await expect(other).toHaveAttribute("data-access","hidden");
    await other.click();
    await peer.keyboard.press("Control+1");
    await expect(dialog(peer)).toHaveCount(0);
    await peer.locator('[data-cell="0:0"]').click();
    const d = await open(peer);
    await expect(d.getByLabel("格式预览")).toHaveText("Mine");
    expect((await assign(false)).ok()).toBeTruthy();
    await expect(d).toHaveCount(0);
    await expect(peer.locator('[data-cell="0:0"]')).toHaveAttribute("data-access","hidden");
    await expect(peer.locator("body")).not.toContainText("Mine");
  } finally {await peer.close();}
});
