import {expect, type Page} from "@playwright/test";
import {test} from "./ribbon-fixture.js";

async function editRule(page:Page, type?:string, row=0, column=0) {
  await page.locator('[data-cell="'+row+':'+column+'"]').click({button:"right"});
  await page.getByRole("menuitem",{name:"数据验证",exact:true}).click();
  const dialog=page.getByRole("dialog",{name:"数据验证",exact:true});
  await expect(dialog).toBeVisible();
  if (type) await dialog.getByLabel("验证规则").selectOption(type);
  return dialog;
}

test("跨表下拉引用实时读取去重后的文本、公式和数字，修改来源后不复用旧选项",async({page,sheet},info)=>{
  const tabs=page.locator(".ss__sheet-tab");
  await sheet.commit(()=>page.getByTitle("新建工作表").click());
  await expect(tabs.last()).toContainText("Sheet 2");
  await sheet.write("华东");
  await sheet.write("=2+3",1);
  await sheet.write("华东",2);
  await sheet.write("7",3);
  await tabs.first().click();
  const dialog=await editRule(page,"listRange");
  await dialog.getByLabel("选项来源区域").fill("'Sheet 2'!A1:A5");
  await dialog.getByLabel("允许多选").check();
  const saved=await sheet.commit(()=>dialog.getByText("应用验证").click());
  expect(saved.metadata.dataValidations[0]).toMatchObject({multiple:true,kind:{type:"listRange",value:"='Sheet 2'!A1:A5"}});
  const open=page.getByRole("button",{name:"展开 A1 下拉选项"});
  const picker=page.getByRole("dialog",{name:"下拉选择 A1"});
  await open.click();
  await expect(picker.getByRole("option")).toHaveText(["华东","5","7"]);
  await picker.getByRole("option",{name:"华东"}).click();
  await picker.getByRole("option",{name:"5"}).click();
  await picker.screenshot({path:info.outputPath("range.png")});
  await sheet.commit(()=>picker.getByText("确定",{exact:true}).click());
  await expect(sheet.cell()).toHaveText("华东, 5");
  await tabs.last().click();
  await sheet.write("华北",3);
  await tabs.first().click();
  await open.click();
  await expect(picker.getByRole("option")).toHaveText(["华东","5","华北"]);
  await picker.press("Escape");
  await editRule(page);
  await expect(dialog.getByLabel("选项来源区域")).toHaveValue("='Sheet 2'!A1:A5");
});

test("文本长度限制保留前导零，重复值与短编号不能落盘",async({page,sheet})=>{
  await sheet.select(0,0,2,0);
  const dialog=await editRule(page,"textLength");
  await dialog.getByLabel("比较条件").selectOption("equal");
  await dialog.getByLabel("目标长度").fill("3");
  await dialog.getByLabel("错误提示").fill("请填三位编号");
  await sheet.commit(()=>dialog.getByText("应用验证").click());
  await sheet.write("007");
  expect((await sheet.read()).sheet.cells[0].value).toBe("007");
  const invalid=async(row:number,column:number,value:string,message:string)=>{
    const before=await sheet.read();
    await sheet.cell(row,column).dblclick();
    const editor=page.locator("input.ss-grid__editor");
    await editor.fill(value);
    await editor.press("Enter");
    await expect(page.getByRole("alert")).toContainText(message);
    expect(await sheet.read()).toEqual(before);
    if (await editor.isVisible()) await editor.press("Escape");
  };
  await invalid(1,0,"99","请填三位编号");
  await sheet.write("099",1);
  await sheet.select(0,1,2,1);
  await editRule(page,"unique",0,1);
  await dialog.getByLabel("错误提示").fill("编号重复");
  await sheet.commit(()=>dialog.getByText("应用验证").click());
  await sheet.write("AbC",0,1);
  await invalid(1,1,"abc","编号重复");
  await sheet.write("XYZ",1,1);
  await editRule(page);
  await expect(dialog.getByLabel("比较条件")).toHaveValue("equal");
  await expect(dialog.getByLabel("目标长度")).toHaveValue("3");
});

test("日期不介于条件排除整个区间，方向键跳过不可选日期",async({page,sheet})=>{
  await sheet.write("2028-04-02");
  const dialog=await editRule(page,"date");
  await dialog.getByLabel("比较条件").selectOption("notBetween");
  await dialog.getByLabel("开始日期").fill("2028-04-03");
  await dialog.getByLabel("结束日期").fill("2028-04-05");
  await sheet.commit(()=>dialog.getByText("应用验证").click());
  await sheet.write("2028-04-01");
  await page.getByRole("button",{name:"选择日期 A1"}).click();
  const day=(d:string)=>page.getByRole("button",{name:"2028-04-0"+d,exact:true});
  await expect(day("2")).toBeEnabled();
  await expect(day("3")).toBeDisabled();
  await expect(day("5")).toBeDisabled();
  await day("2").press("ArrowRight");
  await expect(day("6")).toBeFocused();
  await sheet.commit(()=>day("6").press("Enter"));
  await expect(sheet.cell()).toContainText("2028-04-06");
});

test("选项颜色在重开、选取和编辑后保留，删除选项时清除",async({page,sheet})=>{
  const dialog=await editRule(page,"list");
  await dialog.getByRole("textbox", { name: "下拉选项", exact: true }).fill("完成\n待办");
  await dialog.getByRole("button",{name:"设置 完成 的标签颜色"}).click();
  await dialog.getByLabel("完成 的颜色", {exact:true}).fill("#198755");
  const saved=await sheet.commit(()=>dialog.getByText("应用验证").click());
  expect(saved.metadata.dataValidations[0].optionColors).toEqual({"完成":"#198755"});
  await page.reload();
  await page.getByRole("button",{name:"展开 A1 下拉选项"}).click();
  const option=page.getByRole("option",{name:"完成"});
  await expect(option.locator(".ss-validation__pill")).toHaveCSS("color","rgb(25, 135, 85)");
  await sheet.commit(()=>option.click());
  await editRule(page);
  await dialog.getByRole("textbox", { name: "下拉选项", exact: true }).fill("待办\n处理中");
  const updated=await sheet.commit(()=>dialog.getByText("保存修改").click());
  expect(updated.metadata.dataValidations[0].optionColors).toBeUndefined();
});

test("筛选列头切换个人区间与空值，发布共享条件并从工具栏清除",async({page,sheet},info)=>{
  for (const [row,text] of ["金额","=2+3","10","15"].entries()) await sheet.write(text,row);
  await sheet.select(0,0,4,0);
  await page.getByRole("tab",{name:"数据",exact:true}).click();
  const toolbar=page.getByRole("toolbar",{name:"数据",exact:true});
  await sheet.commit(()=>toolbar.getByRole("button",{name:"筛选",exact:true}).click());
  const open=page.getByRole("button",{name:"筛选 A 列",exact:true});
  const menu=page.getByRole("dialog",{name:"筛选 A 列"});
  await open.click();
  await menu.getByLabel("筛选对所有人可见").uncheck();
  await menu.getByRole("tab",{name:"按条件筛选"}).click();
  await menu.getByLabel("筛选条件").selectOption("between");
  await menu.getByLabel("最小值").fill("10");
  await menu.getByLabel("最大值").fill("4");
  await expect(menu.getByText("确定",{exact:true})).toBeDisabled();
  await menu.getByLabel("最大值").fill("15");
  await menu.screenshot({path:info.outputPath("between.png")});
  await menu.getByText("确定",{exact:true}).click();
  await expect(sheet.cell(1)).toHaveCount(0);
  await expect(sheet.cell(2)).toBeVisible();
  await expect(sheet.cell(3)).toBeVisible();
  expect((await sheet.read()).sheet.metadata.autoFilter?.columns).toHaveLength(0);
  await open.click();
  await expect(menu.getByLabel("最大值")).toHaveValue("15");
  await menu.getByLabel("筛选条件").selectOption("isBlank");
  await menu.getByLabel("筛选对所有人可见").check();
  const changed=await sheet.commit(()=>menu.getByText("确定",{exact:true}).click());
  expect(changed.metadata.autoFilter?.columns[0].predicate).toEqual({type:"isBlank"});
  await expect(sheet.cell(3)).toHaveCount(0);
  await expect(sheet.cell(4)).toBeVisible();
  await toolbar.getByRole("button",{name:"筛选选项",exact:true}).click();
  await sheet.commit(()=>page.getByRole("menuitem",{name:"清除当前列筛选",exact:true}).click());
  await expect(sheet.cell(1)).toBeVisible();
});

test("大列表翻页、方向键和全量搜索定位未渲染的选项",async({page,sheet})=>{
  const dialog=await editRule(page,"list");
  await dialog.getByRole("textbox", { name: "下拉选项", exact: true }).fill(Array.from({length:205},(_,i)=>"分部"+(i+1)).join("\n"));
  await sheet.commit(()=>dialog.getByText("应用验证").click());
  await page.getByRole("button",{name:"展开 A1 下拉选项"}).click();
  const picker=page.getByRole("dialog",{name:"下拉选择 A1"});
  await expect(picker.getByRole("option")).toHaveCount(100);
  await picker.getByText("下一页").click();
  await expect(picker.getByRole("option").first()).toHaveText("分部101");
  const search=picker.getByRole("combobox");
  await search.press("ArrowUp");
  await expect(search).toHaveAttribute("aria-activedescendant","ss-choice-99");
  await expect(picker.getByRole("option").last()).toHaveText("分部100");
  await search.fill("分部205");
  await expect(picker.getByRole("option")).toHaveCount(1);
  await sheet.commit(()=>search.press("Enter"));
  await expect(sheet.cell()).toHaveText("分部205");
});

test("编辑标签能连续打字，添加和改名不会截断第 513 项之后的列表", async ({page,sheet}) => {
  const dialog = await editRule(page,"list");
  const items = Array.from({length: 517}, (_, i) => "部门" + (i + 1));
  const all = dialog.getByRole("textbox", { name: "下拉选项", exact:true });
  await all.fill(items.join("\n"));
  await dialog.getByLabel("新增下拉选项").fill("总部");
  await dialog.getByText("＋ 添加选项").click();
  const name = dialog.getByRole("textbox", {name:"选项 部门1", exact:true});
  await name.selectText();
  await page.keyboard.type("Office");
  await page.keyboard.press("Enter");
  await expect(all).toHaveValue(["Office", ...items.slice(1), "总部"].join("\n"));
  await dialog.getByRole("button", {name:"设置 Office 的标签颜色"}).click();
  await dialog.getByRole("button", {name:"Office 设为绿色"}).click();
  await dialog.getByRole("button", {name:"删除选项 部门2", exact:true}).click();
  await expect(all).toHaveValue(["Office", ...items.slice(2), "总部"].join("\n"));
  await dialog.getByRole("button",{name:"关闭数据验证"}).click();
  expect((await sheet.read()).revision).toBe(1);
});
