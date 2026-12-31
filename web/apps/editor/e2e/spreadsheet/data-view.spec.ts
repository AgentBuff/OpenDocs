import { expectTheme, themeCycle } from "../support/themeChecks.js";
import { expect, type Page } from "@playwright/test";
import { test } from "./ribbon-fixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const mark = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl("表格", area, label));
async function tab(page: Page, name: string) {
  await page.getByRole("tab", { name, exact: true }).click();
  const bar = page.getByRole("toolbar", { name, exact: true });
  await expect(bar).toBeVisible();
  return (label: string) => bar.getByRole("button", { name: label, exact: true });
}
const item = (page: Page, name: string) => page.getByRole("menuitem", { name, exact: true });

test("手动计算保留传递依赖，立即计算、F9 和切回自动模式更新结果", async ({ page, sheet }) => {
  const { write, cell, commit, read } = sheet;
  await write("5");
  await write("=A1*2",0,1);
  await write("=B1+1",0,2);
  await expect(cell(0,2)).toHaveText("11");
  const button = await tab(page, "公式");
  const select = async (label: string) => {
    await button("计算选项").click();
    await item(page, label).click();
  };
  const status = page.getByRole("button", { name:"手动计算 · 立即计算 (F9)" });
  await commit(() => select("手动计算"));
  await expect(status).toBeVisible();
  await write("8");
  await expect(cell()).toHaveText("8");
  await expect(cell(0,1)).toHaveText("10");
  await expect(cell(0,2)).toHaveText("11");
  const before = await read();
  await select("立即计算");
  await expect(cell(0,2)).toHaveText("17");
  expect(await read()).toEqual(before);
  await write("10");
  await expect(cell()).toHaveText("10");
  await expect(cell(0,2)).toHaveText("17");
  await cell().click();
  await page.keyboard.press("F9");
  await expect(cell(0,2)).toHaveText("21");
  await write("12");
  await expect(cell()).toHaveText("12");
  await expect(cell(0,2)).toHaveText("21");
  await status.click();
  await expect(cell(0,2)).toHaveText("25");
  mark("状态栏 · 手动计算", "手动计算 · 立即计算 (F9)");
  await write("14");
  await expect(cell()).toHaveText("14");
  await expect(cell(0,2)).toHaveText("25");
  await page.reload();
  await expect(status).toBeVisible();
  await expect(cell(0,2)).toHaveText("29");
  await write("20");
  await expect(cell()).toHaveText("20");
  await expect(cell(0,2)).toHaveText("29");
  await tab(page, "公式");
  await commit(() => select("自动计算"));
  await expect(status).toBeHidden();
  await expect(cell(0,2)).toHaveText("41");
  await write("30");
  await expect(cell(0,2)).toHaveText("61");
  expect((await read()).sheet.cells[2]).toMatchObject({ value: null, formula: "=B1+1" });
  mark("公式","计算选项");
  mark("公式 · 计算选项","自动计算","手动计算","立即计算");
});

test("公式自动求和和显示公式跨栏联动，隐藏零值不影响公式或文本", async ({ page, sheet }) => {
  const { write, cell, select, read, commit } = sheet;
  await write("0");
  await write("=A1*2",0,1);
  await write("10",1);
  await write("-10",2);
  await select(1,0,2,0);
  const formula = await tab(page, "公式");
  const saved = await commit(() => formula("自动求和").click());
  expect(saved.cells.find(c => c.row===3)?.formula).toBe("=SUM(A2:A3)");
  await expect(cell(3)).toHaveText("0");
  mark("公式","自动求和");
  const initial = await read();
  await formula("显示公式").click();
  await expect(cell(3)).toHaveText("=SUM(A2:A3)");
  const view = await tab(page, "视图");
  await expect(view("显示公式")).toHaveAttribute("aria-pressed","true");
  await view("显示零值").click();
  await expect(cell()).toHaveText("");
  await expect(cell(0,1)).toHaveText("=A1*2");
  await view("显示公式").click();
  await expect(cell(0,1)).toHaveText("");
  await expect(cell(1)).toHaveText("10");
  await view("显示零值").click();
  await expect(cell(0,1)).toHaveText("0");
  await expect(cell()).toHaveText("0");
  await tab(page,"公式");
  await expect(formula("显示公式")).toHaveAttribute("aria-pressed","false");
  expect(await read()).toEqual(initial);
  mark("公式","显示公式");
  mark("视图","显示公式","显示零值");
});

test("网格线、行列高亮、三种配色和缩放只改变视图", async ({ page, sheet }) => {
  const { write, cell, read } = sheet;
  await write("示例",1,1);
  const initial = await read();
  const view = await tab(page,"视图");
  await view("高亮所在行列").click();
  for (const [row,col] of [[1,2],[2,1]]) await expect(cell(row,col)).toHaveClass(/is-spotlight/);
  await expect(cell()).not.toHaveClass(/is-spotlight/);
  await cell(2,2).click();
  await expect(cell(1,2)).toHaveClass(/is-spotlight/);
  await expect(cell(1,0)).not.toHaveClass(/is-spotlight/);
  await view("高亮所在行列").click();
  await expect(page.locator(".ss-grid__cell.is-spotlight")).toHaveCount(0);
  await view("显示网格线").click();
  await expect(cell()).toHaveCSS("border-right-color","rgba(0, 0, 0, 0)");
  await view("显示网格线").click();
  await expect(cell()).not.toHaveCSS("border-right-color","rgba(0, 0, 0, 0)");
  const getColor = () => cell().evaluate(el => getComputedStyle(el).color);
  const original = await getColor();
  for (const [current, label, id] of themeCycle) {
    await view("主题：" + current).click();
    await expectTheme(page, label, id);
    await expect(view("主题：" + label)).toHaveAttribute("aria-pressed", String(id !== "office-light"));
    if (id === "office-dark") await expect.poll(getColor).not.toBe(original);
  }
  await expect.poll(getColor).toBe(original);
  let previous = 100;
  for (const scale of [75,90,125,150,100]) {
    await view("比例 " + previous + "%").click();
    await item(page, scale + "%").click();
    await expect(cell()).toHaveCSS("width",scale + "px");
    await expect(page.getByLabel("重置缩放")).toHaveText(scale + "%");
    mark("视图 · 比例 100%", scale + "%");
    previous = scale;
  }
  expect(await read()).toEqual(initial);
  mark("视图","高亮所在行列","主题：纯净白","显示网格线","比例 100%");
});

test("无空格的加减、科学计数法、括号和错误恢复", async ({ page, sheet }) => {
  const { write, cell } = sheet;
  for (const [formula,value] of [["=2+2","4"],["=1+2*3","7"],["=8-3-2","3"],["=(1e-3+2E+2)*1000","200001"],["=1--2","3"]]) {
    await write(formula);
    await expect(cell()).toHaveText(value);
  }
  await page.reload();
  await expect(cell()).toHaveText("3");
  await cell().click();
  await expect(page.getByRole("textbox",{ name:"公式栏", exact:true })).toHaveValue("=1--2");
});

test("筛选条件按文本和公式计算值生效，清除后恢复每一行", async ({ page, sheet }) => {
  const { write, cell, select, commit } = sheet;
  await write("站点与金额",0);
  for (const [row,value] of ["杭州站","=2+3","10","15"].entries()) await write(value,row+1);
  await select(0,0,4,0);
  const button = await tab(page,"数据");
  const active = await commit(() => button("筛选").click());
  expect(active.metadata.autoFilter?.range).toEqual({startRow:0,startColumn:0,endRow:4,endColumn:0});
  for (const [condition, input, type, visible] of [
    ["等于","5","equals",1],["小于","9","lessThan",1],["大于","10","greaterThan",3],["包含","杭州","contains",0],
  ] as const) {
    await button("筛选选项").click();
    await item(page,"按条件筛选当前列…").click();
    const menu = page.getByRole("dialog",{ name:"筛选 A 列" });
    await expect(menu.getByRole("tab",{ name:"按条件筛选", exact:true })).toHaveAttribute("aria-selected","true");
    await menu.getByLabel("筛选条件").selectOption(type);
    await menu.getByLabel("条件值").fill(input);
    const saved = await commit(() => menu.getByRole("button",{ name:"确定", exact:true }).click());
    expect(saved.metadata.autoFilter?.columns[0].predicate).toEqual({ type, value:type==="contains"?input:Number(input) });
    await expect(cell(0)).toContainText("站点与金额");
    await expect(page.getByRole("button",{name:"筛选 A 列",exact:true})).toBeVisible();
    for (let r=0;r<4;r++) await expect(cell(r+1),condition+" "+r).toHaveCount(r===visible ? 1:0);
    await button("筛选选项").click();
    await commit(() => item(page,"清除当前列筛选").click());
    for (let r=0;r<5;r++) await expect(cell(r)).toBeVisible();
    mark("数据 · 筛选选项","按条件筛选当前列…","清除当前列筛选");
  }
  expect((await commit(() => button("筛选").click())).metadata.autoFilter).toBeNull();
  mark("数据","筛选","筛选选项");
});

for (const [label,type,min,max,bad,good] of [
  ["列表（逗号分隔）","list","甲，乙","","丙","乙"],
  ["整数范围","wholeNumber","1","10","7.5","=2+2"],
  ["小数范围","decimal","0.5","2.5","文本","2.5"],
  ["日期序列范围","date","2025-12-09","2028-09-04","不是日期","46000"],
  ["自定义公式","customFormula","=B1>$A1","","5","8"],
] as const) {
  test("数据验证拒绝无效输入，保留合法值 · "+label, async ({ sheet, page }) => {
    const { write, read, cell, select, commit } = sheet;
    await write("1");
    await write("6",1);
    await select(0,1,1,1);
    const button = await tab(page,"数据");
    await button("数据验证").click();
    await item(page,"新建 / 编辑数据验证…").click();
    const dialog = page.getByRole("dialog",{ name:"数据验证", exact:true });
    await dialog.getByLabel("验证规则").selectOption(type);
    if (type === "list") {
      await dialog.getByLabel("下拉选项",{ exact:true }).fill(min);
    } else if (type === "customFormula") {
      await dialog.getByLabel("验证公式").fill(min);
    } else if (type === "date") {
      await dialog.getByLabel("开始日期").fill(min);
      await dialog.getByLabel("结束日期").fill(max);
    } else {
      await dialog.getByLabel("最小值").fill(min);
      if (max) await dialog.getByLabel("最大值").fill(max);
    }
    await dialog.getByLabel("允许空白").uncheck();
    await dialog.getByLabel("错误提示").fill("请重新填写 "+label);
    const applied = await commit(() => dialog.getByRole("button",{ name:"应用验证", exact:true }).click());
    const rule = applied.metadata.dataValidations[0];
    expect(rule).toMatchObject({kind:{type},allowBlank:false,range:{startRow:0,startColumn:1,endRow:1,endColumn:1}});
    const old = await read();
    await cell(1,1).dblclick();
    const editor = page.locator("input.ss-grid__editor");
    await editor.fill(bad);
    await editor.press("Enter");
    await expect(page.getByRole("alert")).toContainText("请重新填写 "+label);
    expect(await read()).toEqual(old);
    await write(good,1,1);
    await expect(cell(1,1)).toHaveText(good.startsWith("=")?"4":good);
    await page.reload();
    await expect(cell(1,1)).toHaveText(good.startsWith("=")?"4":good);
    expect((await read()).sheet.metadata.dataValidations[0]).toEqual(rule);
    mark("数据","数据验证");
    mark("数据 · 数据验证","新建 / 编辑数据验证…");
  });
}

for (const tool of ["数据","效率工具"]) {
  test(tool+"分列、去重及复制后的转置粘贴", async ({ page, sheet }) => {
    const { write, cell, button, commit, select } = sheet;
    for(const [row,value] of ["字段,额度","甲,11","甲,11","乙,22"].entries()) await write(value,row);
    const action = await tab(page,tool);
    const run = (name:string, submit:string) => commit(async () => {
      if (tool === "数据" && name === "删除重复项") {
        await action("重复项").click();
        await item(page,"删除重复项…").click();
      } else {
        await action(name).click();
      }
      await page.getByRole("dialog",{name,exact:true}).getByRole("button",{name:submit}).click();
    });
    await select(0,0,3,0);
    await run("分列","执行分列");
    await expect(cell(3,1)).toHaveText("22");
    await expect(cell(0,1)).toHaveText("额度");
    await select(0,0,3,1);
    await run("删除重复项","删除重复行");
    await expect(cell(2)).toHaveText("乙");
    await expect(cell(3)).toHaveText("");
    if (tool === "效率工具") {
      await tab(page,"开始");
      await select(0,0,2,1);
      await button("复制").click();
      await expect(button("粘贴")).toBeEnabled();
      await cell(5,1).click();
      await tab(page,tool);
      await commit(() => action("转置粘贴").click());
      for (const [i,text] of ["字段","甲","乙","额度","11","22"].entries()) {
        await expect(cell(5+Math.floor(i/3),1+i%3)).toHaveText(text);
      }
      mark(tool,"分列","删除重复项","转置粘贴");
    } else {
      mark(tool,"分列","重复项");
      mark("数据 · 重复项","删除重复项…");
    }
  });
}

test("批量清洗、填零、合并相同项后撤销", async ({ page, sheet }) => {
  const { write, select, cell, commit } = sheet;
  await write("Ab   c");
  await write("ab c",1);
  await select(0,0,2,0);
  const tool = await tab(page,"效率工具");
  for (const [name, text] of [["清除首尾及多余空格","Ab c"],["英文全部转大写","AB C"],["英文全部转小写","ab c"],["空白单元格填充 0","0"]]) {
    await commit(async () => {
      await tool("批量清洗").click();
      await item(page,name).click();
    });
    await expect(cell(text==="0"?2:0)).toHaveText(text);
    mark("效率工具 · 批量清洗",name);
  }
  const saved = await commit(() => tool("合并相同项").click());
  expect(saved.metadata.mergedRanges).toEqual([{startRow:0,startColumn:0,endRow:1,endColumn:0}]);
  await expect(cell(1)).toHaveCount(0);
  await tab(page,"开始");
  await sheet.click("撤销");
  await expect(cell(1)).toHaveText("ab c");
  mark("效率工具","批量清洗","合并相同项");
});

test("窄窗口状态栏可浏览长统计，聚光灯同步，缩放达到上下限时阻止越界", async ({ page, sheet }, info) => {
  const { cell, read, select, write } = sheet;
  await write("22");
  await write("=A1*2", 0, 1);
  await write("预算", 0, 2);
  const book = await read();
  await page.setViewportSize({ width: 390, height: 540 });
  await select(0, 0, 0, 2);
  const status = page.locator(".ss__statusbar");
  const summary = status.getByRole("group", { name: "当前选区与统计" });
  await expect(summary.locator("strong")).toHaveText(["3", "66", "33", "44", "22"]);
  const toggle = status.getByRole("button", { name: "聚光灯" });
  const smaller = status.getByLabel("缩小");
  const bigger = status.getByLabel("放大");
  const reset = status.getByLabel("重置缩放");
  await expect(toggle).toBeInViewport({ ratio: 1 });
  await expect(bigger).toBeInViewport({ ratio: 1 });
  expect(await status.evaluate(el => el.scrollHeight <= el.clientHeight)).toBe(true);
  expect(await summary.evaluate(el => el.scrollWidth > el.clientWidth)).toBe(true);
  await summary.focus();
  await summary.press("ArrowRight");
  await expect.poll(() => summary.evaluate(el => el.scrollLeft)).toBeGreaterThan(0);
  await summary.press("ArrowLeft");
  await expect.poll(() => summary.evaluate(el => el.scrollLeft)).toBe(0);
  await summary.press("End");
  await expect.poll(() => summary.evaluate(el => el.scrollLeft)).toBeGreaterThan(0);
  await summary.press("Home");
  await expect.poll(() => summary.evaluate(el => el.scrollLeft)).toBe(0);
  await expect(summary.locator("strong")).toHaveText(["3", "66", "33", "44", "22"]);
  await info.attach("status-narrow.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
  await cell(1,1).click();
  await toggle.click();
  await expect(toggle).toHaveAttribute("aria-pressed", "true");
  await expect(cell(1,0)).toHaveClass(/is-spotlight/);
  await expect(cell(0,1)).toHaveClass(/is-spotlight/);
  await expect(cell(0,0)).not.toHaveClass(/is-spotlight/);
  await toggle.click();
  await expect(page.locator(".is-spotlight")).toHaveCount(0);
  mark("状态栏","聚光灯");
  for (const [button, label, limit, step] of [[smaller, "缩小", 50, -10], [bigger, "放大", 200, 10]] as const) {
    for (let scale = 100; scale !== limit; scale += step) {
      await button.click();
      await expect(reset).toHaveText((scale + step) + "%");
      await expect(cell()).toHaveCSS("width", (scale + step) + "px");
    }
    mark("状态栏", label);
    await expect(button).toBeDisabled();
    await button.evaluate(el => (el as HTMLButtonElement).click());
    await expect(reset).toHaveText(limit + "%");
    checkedGuard("表格", "状态栏", label);
    await reset.click();
    await expect(cell()).toHaveCSS("width","100px");
    await expect(button).toBeEnabled();
    mark("状态栏","重置缩放");
  }
  expect(await read()).toEqual(book);
});
