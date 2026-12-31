import {expect,test,type Page} from "@playwright/test";
import {sheetSession} from "../support/sheetIdentity.js";
import {book,cell,create,root,save,select,sheetId,value} from "./range-fixture.js";

const active = (p:Page) => p.locator(".ss__formula-cell");
const status = (p:Page) => p.getByRole("group",{name:"当前选区与统计"});
const bar = (p:Page) => p.getByRole("textbox",{name:"公式栏"});
const draft = (p:Page) => p.locator(".ss-grid__editor");
const formula = (r:number,c:number,formula:string) => ({...value(r,c,null),formula});
const numbers = [10,20,30,40].map((n,i)=>value(i,0,n));

test("Ctrl 和 ⌘ 方向键跨越空白跳到数据边缘，空结果公式与零占位，边界不扩表",async({page,request})=>{
  const at=await book(page,request,[value(0,0,0),formula(1,0,'=IF(A1=0,"",1)'),value(2,0,false),
    value(5,0,"后段"),value(6,0,9),value(6,2,1),value(6,3,2)]);
  for (const [key,address] of [
    ["Control+ArrowDown","A3"],["Meta+ArrowDown","A6"],["Control+ArrowDown","A7"],
    ["Control+ArrowRight","C7"],["Control+ArrowRight","D7"],["Control+ArrowRight","Z7"],
    ["Control+ArrowDown","Z1000"],["Control+ArrowDown","Z1000"],["Control+Home","A1"],
    ["Control+End","D7"],["Meta+ArrowLeft","C7"],["Control+ArrowLeft","A7"],["Control+ArrowUp","A6"],
    ["Control+ArrowUp","A3"],["Control+ArrowUp","A1"],
  ]) {
    await page.keyboard.press(key);
    await expect(active(page)).toHaveText(address);
  }
  await at(2);
});

test("反向 Shift 扩选和收缩保留活动格，Ctrl+Enter 批量输入一次撤销",async({page,request})=>{
  const at=await book(page,request,numbers);
  await cell(page,3,1).click();
  await page.keyboard.press("Shift+ArrowUp");
  await page.keyboard.press("Shift+ArrowUp");
  await expect(status(page)).toContainText("选区 B2:B4");
  await page.keyboard.press("Shift+ArrowDown");
  await expect(status(page)).toContainText("选区 B3:B4");
  await expect(active(page)).toHaveText("B4");
  await page.keyboard.type("=A4*2");
  await draft(page).press("Control+Enter");
  const result=await at(3);
  expect([result(2,1),result(3,1)]).toEqual(["=A3*2","=A4*2"]);
  await expect(cell(page,2,1)).toHaveText("60");
  await page.locator(".ss-grid__viewport").focus();
  await page.keyboard.press("Control+z");
  expect((await at(4))(2,1)).toBeUndefined();
  await expect(cell(page,3,1)).toHaveText("");
});

test("Ctrl+Shift 扩选保留其他区域，选区跨过视口可继续收缩",async({page,request},info)=>{
  const at=await book(page,request,[...numbers,value(0,2,11),value(1,2,22),value(2,2,35),value(1750,5,7)]);
  await page.keyboard.press("Control+Shift+ArrowDown");
  await expect(status(page)).toContainText("选区 A1:A4");
  await cell(page,0,2).click({modifiers:["ControlOrMeta"]});
  await page.keyboard.press("Meta+Shift+ArrowDown");
  await expect(page.getByText("已选 2 个区域")).toHaveAttribute("title","A1:A4、C1:C3");
  await expect(page.getByLabel("选区统计").locator("strong")).toHaveText(["7","168","24","40","10"]);
  await page.screenshot({path:info.outputPath("keyboard-areas.png"),animations:"disabled"});
  await page.keyboard.press("Escape");
  await page.keyboard.press("Control+Shift+End");
  await expect(status(page)).toContainText("选区 C1:F1751");
  await expect(cell(page,1750,5)).toBeInViewport();
  await page.keyboard.press("Shift+ArrowUp");
  await expect(status(page)).toContainText("选区 C1:F1750");
  await page.keyboard.press("Control+Home");
  await expect(cell(page,0,0)).toBeInViewport();
  await at(2);
});

test("Ctrl+A 从当前区域扩大到全表，保留活动单元格，编辑文字时仅选输入框",async({page,request})=>{
  const at=await book(page,request,[...numbers,value(0,1,"金额"),value(2,1,8),value(5,4,9)]);
  await cell(page,2,1).click();
  await page.keyboard.press("Control+a");
  await expect(status(page)).toContainText("选区 A1:B4");
  await expect(active(page)).toHaveText("B3");
  await expect(bar(page)).toHaveValue("8");
  await page.keyboard.press("Meta+a");
  await expect(status(page)).toContainText("选区 A1:Z1000");
  await cell(page,0,1).dblclick();
  await draft(page).press("ControlOrMeta+a");
  await page.keyboard.type("new");
  await expect(draft(page)).toHaveValue("new");
  await draft(page).press("Escape");
  await expect(cell(page,0,1)).toHaveText("金额");
  await at(2);
});

test("Shift 空格整行、Ctrl 空格整列，方向键或 Shift 列头可以多选再收缩",async({page,request})=>{
  const at=await book(page,request,numbers);
  await cell(page,2,2).click();
  await page.keyboard.press("Shift+Space");
  await expect(status(page)).toContainText("选区 A3:Z3");
  await page.keyboard.press("Shift+ArrowUp");
  await expect(status(page)).toContainText("选区 A2:Z3");
  await page.keyboard.press("Shift+ArrowDown");
  await expect(status(page)).toContainText("选区 A3:Z3");
  await cell(page,2,2).click();
  await page.keyboard.press("Control+Space");
  await expect(status(page)).toContainText("选区 C1:C1000");
  await page.keyboard.press("Shift+ArrowLeft");
  await expect(status(page)).toContainText("选区 B1:C1000");
  await page.locator('.ss-grid__colhead-cell[data-col="4"]').click({modifiers:["Shift"]});
  await expect(status(page)).toContainText("选区 C1:E1000");
  await page.keyboard.press("Control+Shift+Space");
  await expect(status(page)).toContainText("选区 A1:Z1000");
  await expect(draft(page)).toHaveCount(0);
  await at(2);
});

test("格内点选后用 Ctrl+Shift 延伸公式范围，保留绝对地址并回车计算",async({page,request},info)=>{
  const at=await book(page,request,numbers);
  await cell(page,5,1).click();
  await page.keyboard.type("=SUM(");
  await cell(page,0,0).click();
  await draft(page).press("F4");
  await draft(page).press("Control+Shift+ArrowDown");
  await expect(draft(page)).toHaveValue("=SUM($A$1:$A$4");
  await expect(bar(page)).toHaveValue("=SUM($A$1:$A$4");
  await page.screenshot({path:info.outputPath("keyboard-formula.png"),animations:"disabled"});
  await draft(page).press("Enter");
  expect((await at(3))(5,1)).toBe("=SUM($A$1:$A$4)");
  await expect(cell(page,5,1)).toHaveText("100");
});

test("跳过共享筛掉的行和手动隐藏行，合并单元格作为一格移动",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"部门"),value(0,1,"收入"),
    value(1,0,"甲"),value(1,1,101),value(2,0,"乙"),value(3,0,"甲"),value(3,1,303),
    value(4,0,"甲"),value(5,0,"甲"),value(5,1,505),
    {type:"setRowLayout",sheetId,startRow:4,endRow:4,hidden:true},
    {type:"setAutoFilter",sheetId,range:{startRow:0,endRow:5,startColumn:0,endColumn:1}},
    {type:"upsertFilterColumn",sheetId,column:0,predicate:{type:"equals",value:"甲"}},
    {type:"mergeCells",sheetId,range:{startRow:7,endRow:8,startColumn:1,endColumn:2}}]);
  await expect(cell(page,2,0)).toHaveCount(0);
  await cell(page,1,1).click();
  await page.keyboard.press("ArrowDown");
  await expect(active(page)).toHaveText("B4");
  await page.keyboard.press("Control+ArrowDown");
  await expect(active(page)).toHaveText("B6");
  await page.keyboard.press("Control+Shift+ArrowUp");
  await expect(status(page)).toContainText("选区 B1:B6");
  await cell(page,7,1).click();
  await page.keyboard.press("Shift+ArrowRight");
  await expect(status(page)).toContainText("选区 B8:D9");
  await page.keyboard.press("Shift+ArrowLeft");
  await expect(status(page)).toContainText("选区 B8:C9");
  await page.keyboard.press("ArrowDown");
  await expect(active(page)).toHaveText("B10");
  await at(2);
});

test("动态数组越过第 1000 行时能直接跳至最后一行和末列",async({page,request})=>{
  const at=await book(page,request,[formula(0,0,"=SEQUENCE(1005,2)")]);
  await expect(cell(page,1,1)).toHaveText("4");
  await page.keyboard.press("Control+ArrowDown");
  await expect(active(page)).toHaveText("A1005");
  await expect(cell(page,1004,0)).toHaveText("2009");
  await page.keyboard.press("Control+End");
  await expect(active(page)).toHaveText("B1005");
  await expect(cell(page,1004,1)).toHaveText("2010");
  await page.keyboard.press("Control+Shift+Home");
  await expect(status(page)).toContainText("选区 A1:B1005");
  await at(2);
});

test("跨表引用从源表展开，跳过隐藏行，收回后写到原表",async({page,request})=>{
  const at=await book(page,request,[value(0,0,500),{type:"createSheet",id:"other",name:"销售 明细"},
    ...numbers.map(c=>({...c,sheetId:"other"})),{type:"setRowLayout",sheetId:"other",startRow:3,endRow:3,hidden:true}]);
  await page.locator(".ss__sheet-tab").first().click();
  await cell(page,2,1).click();
  await page.keyboard.type("=SUM(");
  await page.locator(".ss__sheet-tab").last().click();
  await cell(page,0,0).click();
  await bar(page).press("Control+Shift+ArrowDown");
  await expect(bar(page)).toHaveValue("=SUM('销售 明细'!A1:A3");
  await bar(page).press("Enter");
  expect((await at(3))(2,1)).toBe("=SUM('销售 明细'!A1:A3)");
  await expect(cell(page,2,1)).toHaveText("60");
});

test("整行隐私下 Ctrl+End 和数据边缘仅依据获授权的记录，改派后不沿用原边界",async({browser,request})=>{
  const id=await create(request,"名单键盘访问");
  await save(request,id,1,[value(0,0,"金额"),value(1,0,10),value(1,1,20),value(7,0,333),value(7,5,444)]);
  const url=root(id);
  expect((await request.put(url+"/collaborators/writer",{data:{role:"editor"}})).status()).toBe(204);
  const assign=async(expectedVersion:number,row:number)=>{
    const response=await request.patch(url+"/spreadsheet-protections",{data:{
      sheetId,column:0,enabled:true,wholeRow:true,publicHeader:true,expectedVersion,expectedRevision:2,
      assignments:[{row,userId:"writer"}],
    }});
    expect(response.status(),await response.text()).toBe(200);
  };
  await assign(0,1);
  const page=await browser.newPage(sheetSession("writer"));
  try {
    await page.goto("/?doc="+id);
    await cell(page,0,0).click();
    await page.keyboard.press("Control+End");
    await expect(active(page)).toHaveText("B2");
    await expect(cell(page,7,5)).toHaveAttribute("data-access","hidden");
    await cell(page,1,0).click();
    await page.keyboard.press("Control+ArrowDown");
    await expect(active(page)).toHaveText("A1000");
    await page.keyboard.press("Control+Home");
    await assign(1,7);
    await expect(cell(page,7,5)).toHaveText("444");
    await expect(cell(page,1,0)).toHaveAttribute("data-access","hidden");
    await cell(page,0,0).click();
    await page.keyboard.press("Control+ArrowDown");
    await expect(active(page)).toHaveText("A8");
    await page.keyboard.press("Control+End");
    await expect(active(page)).toHaveText("F8");
    await expect(bar(page)).toHaveValue("444");
  } finally {await page.close();}
});

test("在 2×2 选区内按 Tab 和 Enter 循环录入，Shift 反向移动，刷新逐格核对",async({page,request},info)=>{
  const at=await book(page,request,[value(0,0,"部门"),value(0,1,"一月"),value(0,2,"二月"),value(1,0,"研发"),value(2,0,"设计")]);
  await select(page,1,1,2,2);
  for (const [text,key,next] of [["50","Tab","C2"],["80","Enter","C3"],["90","Shift+Tab","B3"],["60","Enter","C2"]]) {
    await page.keyboard.type(text);
    await draft(page).press(key);
    await expect(active(page)).toHaveText(next);
    await expect(status(page)).toContainText("选区 B2:C3");
    await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  }
  const result=await at(6);
  expect([result(1,1),result(1,2),result(2,1),result(2,2)]).toEqual([50,80,60,90]);
  await page.keyboard.press("Shift+Enter");
  await expect(active(page)).toHaveText("B3");
  await page.keyboard.press("Tab");
  await expect(active(page)).toHaveText("C3");
  await page.keyboard.press("Tab");
  await expect(active(page)).toHaveText("B2");
  await page.keyboard.press("Shift+Tab");
  await expect(active(page)).toHaveText("C3");
  await page.screenshot({path:info.outputPath("keyboard-entry.png"),animations:"disabled"});
  await page.reload();
  await expect(cell(page,2,2)).toHaveText("90");
  await at(6);
});

test("Tab 跳过合并覆盖格及隐藏行，在反向选区内保留起始地址",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"合并"),value(0,2,"末列"),value(2,1,10),
    {type:"setRowLayout",sheetId,startRow:1,endRow:1,hidden:true},
    {type:"mergeCells",sheetId,range:{startRow:0,endRow:0,startColumn:0,endColumn:1}}]);
  await select(page,2,2,0,0);
  for (const [key,next] of [["Tab","A1"],["Tab","C1"],["Shift+Tab","A1"],["Enter","A3"],["Enter","B3"],["Shift+Enter","A3"]]) {
    await page.keyboard.press(key);
    await expect(active(page)).toHaveText(next);
    await expect(status(page)).toContainText("选区 A1:C3");
  }
  await at(2);
});

test("Tab 提交未通过验证时保留草稿和选区，修正后只写一格",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"人数")]);
  await select(page,1,0,1,1);
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  await page.getByRole("button",{name:"数据验证",exact:true}).click();
  await page.getByRole("menuitem",{name:"新建 / 编辑数据验证…",exact:true}).click();
  const dialog=page.getByRole("dialog",{name:"数据验证",exact:true});
  await dialog.getByLabel("验证规则").selectOption("wholeNumber");
  await dialog.getByLabel("最小值").fill("1");
  await dialog.getByLabel("最大值").fill("10");
  await dialog.getByLabel("错误提示").fill("人数应为 1 到 10");
  await dialog.getByRole("button",{name:"应用验证",exact:true}).click();
  await at(3);
  await select(page,1,0,1,1);
  await page.keyboard.type("23");
  await draft(page).press("Tab");
  await expect(page.getByRole("alert")).toContainText("人数应为 1 到 10");
  await expect(draft(page)).toHaveValue("23");
  await expect(active(page)).toHaveText("A2");
  await at(3);
  await draft(page).fill("8");
  await draft(page).press("Tab");
  await expect(active(page)).toHaveText("B2");
  const result=await at(4);
  expect(result(1,0)).toBe(8);
  expect(result(1,1)).toBeUndefined();
});

test("F2 从末尾编辑，Esc 不写入并将焦点还给网格，Tab 确认移至右侧",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"华东"),formula(0,1,"=1+2")]);
  await page.keyboard.press("F2");
  await expect(draft(page)).toHaveValue("华东");
  await page.keyboard.type("19");
  await expect(draft(page)).toHaveValue("华东19");
  await draft(page).press("Escape");
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await expect(cell(page,0,0)).toHaveText("华东");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("F2");
  await page.keyboard.type("*3");
  await expect(draft(page)).toHaveValue("=1+2*3");
  await draft(page).press("Tab");
  await expect(active(page)).toHaveText("C1");
  await expect(cell(page,0,1)).toHaveText("7");
  const current=await at(3);
  expect(current(0,0)).toBe("华东");
  expect(current(0,1)).toBe("=1+2*3");
});

test("离线跳转后扩选远端数据并输入，恢复联网只有一笔批量提交",async({page,request,context})=>{
  const at=await book(page,request,[value(0,0,10),value(2000,0,12),value(2001,0,15),value(2002,0,17)]);
  await context.setOffline(true);
  try {
    await page.keyboard.press("Control+ArrowDown");
    await expect(active(page)).toHaveText("A2001");
    await expect(cell(page,2000,0)).toHaveText("12");
    await page.keyboard.press("Control+Shift+ArrowDown");
    await expect(status(page)).toContainText("选区 A2001:A2003");
    await page.keyboard.type("81");
    await draft(page).press("Control+Enter");
    await expect(cell(page,2002,0)).toHaveText("81");
    expect((await at(2))(2001,0)).toBe(15);
  } finally {await context.setOffline(false);}
  const result=await at(3);
  expect([result(0,0),result(2000,0),result(2001,0),result(2002,0)]).toEqual([10,81,81,81]);
});

test("普通网格的 Home 与 End 到本行两端，翻页穿过隐藏行，方向键收回选区",async({page,request})=>{
  const at=await book(page,request,[value(0,0,1),{type:"setRowLayout",sheetId,startRow:2,endRow:8,hidden:true}]);
  await cell(page,1,2).click();
  await page.keyboard.press("Shift+End");
  await expect(status(page)).toContainText("选区 C2:Z2");
  await page.keyboard.press("Shift+Home");
  await expect(status(page)).toContainText("选区 A2:C2");
  await page.keyboard.press("Shift+PageDown");
  await expect(status(page)).toContainText("选区 A2:C29");
  await page.keyboard.press("Shift+PageUp");
  await expect(status(page)).toContainText("选区 A2:C2");
  await page.keyboard.press("ArrowRight");
  await expect(active(page)).toHaveText("D2");
  await expect(status(page)).not.toContainText("选区 ");
  await at(2);
});

test("格内长公式只在右侧空白处展开，仍能点到下层空格并拖选",async({page,request},info)=>{
  const at=await book(page,request,[value(0,2,"已有内容"),value(1,1,5)]);
  const start=(await cell(page,0,0).boundingBox())!;
  const next=(await cell(page,0,1).boundingBox())!;
  const occupied=(await cell(page,0,2).boundingBox())!;
  await page.keyboard.type("=SUM(");
  const input=draft(page);
  await input.fill("=100000000000000+SUM(");
  await expect.poll(async()=> (await input.boundingBox())!.width).toBeGreaterThan(start.width+12);
  await page.mouse.move(next.x+8,next.y+11);
  await page.mouse.down();
  await expect(input).toHaveValue("=100000000000000+SUM(B1");
  await page.mouse.move(next.x+10,next.y+next.height+13);
  await page.mouse.up();
  await expect(input).toHaveValue("=100000000000000+SUM(B1:B2");
  const box=(await input.boundingBox())!;
  expect(box.x+box.width).toBeLessThanOrEqual(occupied.x);
  await expect(cell(page,0,2)).toHaveText("已有内容");
  await expect.poll(()=>input.evaluate(el=>el.scrollWidth-el.clientWidth-el.scrollLeft)).toBeLessThanOrEqual(1);
  await page.screenshot({path:info.outputPath("inline-wide.png"),animations:"disabled"});
  await input.press("Enter");
  expect((await at(3))(0,0)).toBe("=100000000000000+SUM(B1:B2)");
  await expect(bar(page)).toHaveValue("=100000000000000+SUM(B1:B2)");
});

test("窄屏长公式不改变表格宽度，在末列收回到一格，取消保留原值",async({page,request})=>{
  await page.setViewportSize({width:390,height:780});
  const at=await book(page,request,[value(0,25,9)]);
  const view=page.locator(".ss-grid__viewport");
  const initial=await view.evaluate(el=>el.scrollWidth);
  await page.keyboard.press("End");
  await expect(cell(page,0,25)).toBeInViewport();
  await page.keyboard.press("F2");
  await draft(page).fill("=SUM(A2:A3,B4:C5,D4:D5,E6:E9,F1:F8,G2:G9,H4:H8)");
  const last=(await cell(page,0,25).boundingBox())!;
  const field=(await draft(page).boundingBox())!;
  expect(field.width).toBeLessThanOrEqual(last.width);
  expect(await view.evaluate(el=>el.scrollWidth)).toBe(initial);
  await draft(page).press("Escape");
  await expect(cell(page,0,25)).toHaveText("9");
  await at(2);
});

test("冻结表头后按个人升序跳转并连续录入，写入仍对应原姓名行",async({page,request})=>{
  const at=await book(page,request,[value(0,0,"分数"),value(0,1,"姓名"),value(1,0,30),value(1,1,"甲"),
    value(2,0,10),value(2,1,"乙"),value(3,0,20),value(3,1,"丙"),
    {type:"setFreezePane",sheetId,rows:1,columns:1},
    {type:"setAutoFilter",sheetId,range:{startRow:0,endRow:3,startColumn:0,endColumn:1}}]);
  await page.getByRole("button",{name:"筛选 A 列",exact:true}).click();
  const panel=page.getByRole("dialog",{name:"筛选 A 列"});
  const share=panel.getByLabel("筛选对所有人可见");
  if (await share.isChecked()) await share.uncheck();
  await panel.getByText("↑ 个人升序").click();
  await expect(page.getByRole("button",{name:"清除个人排序",exact:true})).toBeVisible();
  await expect.poll(async()=> (await cell(page,2,1).boundingBox())!.y < (await cell(page,1,1).boundingBox())!.y).toBe(true);
  await cell(page,0,1).click();
  await page.keyboard.press("Control+ArrowDown");
  await expect(active(page)).toHaveText("B2");
  await expect(bar(page)).toHaveValue("甲");
  await cell(page,2,1).click();
  await page.keyboard.press("Control+Shift+ArrowDown");
  await page.keyboard.type("second");
  await draft(page).press("Enter");
  await expect(active(page)).toHaveText("B4");
  await expect(bar(page)).toHaveValue("丙");
  await expect(page.locator(".ss-grid__viewport")).toBeFocused();
  await page.keyboard.type("third");
  await draft(page).press("Tab");
  await expect(active(page)).toHaveText("B2");
  const result=await at(4);
  expect([result(1,1),result(2,1),result(3,1)]).toEqual(["甲","second","third"]);
});

test("窄屏快捷键指南可完整阅读快捷键，关闭后网格仍可扩选",async({page,request})=>{
  await page.setViewportSize({width:390,height:780});
  const at=await book(page,request,numbers);
  await page.keyboard.press("Control+/");
  const help=page.getByRole("dialog",{name:"快捷键指南"});
  await expect(help.getByText("Ctrl / ⌘ + Shift + 方向键",{exact:true})).toBeVisible();
  expect(await help.evaluate(el=>el.scrollWidth<=el.clientWidth+1)).toBe(true);
  const last=help.locator("kbd").last();
  await last.scrollIntoViewIfNeeded();
  await expect(last).toBeInViewport();
  await help.getByRole("button",{name:"关闭快捷键指南"}).click();
  await cell(page,0,0).click();
  await page.keyboard.press("Control+Shift+ArrowDown");
  await expect(status(page)).toContainText("选区 A1:A4");
  await at(2);
});
