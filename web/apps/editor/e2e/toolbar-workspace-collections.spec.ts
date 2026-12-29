import { expect, test, type Page } from "@playwright/test";
import { checkedControl, checkedGuard } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const panel = (page: Page) => page.getByRole("dialog", { name: "收集表", exact: true });
const control = (page: Page, name: string) => panel(page).getByRole("button", { name, exact: true });
const button = (page: Page) => page.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "收集表", exact: true });
const row = (page: Page, r: number, c: number) => page.locator('[data-cell="' + r + ':' + c + '"]');
async function open(page: Page, id: string) {
  await page.goto("/?doc=" + id);
  await page.getByRole("tab", { name: "协作" }).click();
  await button(page).click();
  await expect(panel(page)).toBeVisible();
}
function mark(...labels: string[]) { for (const label of labels) checkedControl("表格", "收集表出题", label); }

test("工作台出题、填写范围、跳题、多选、二维码、手机端答卷、刷新统计与暂停", async ({ page, browser, request }, info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要测试身份头");
  test.setTimeout(90000);
  const guest = await browser.newPage({ viewport: { width: 390, height: 844 }, extraHTTPHeaders: { "x-oo-user": "respondent" } });
  const outsider = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": "other" } });
  const btn = (s: string) => control(page, s);
  const dialog = panel(page);
  let id = "";
  try {
    await page.addInitScript(() => Object.defineProperty(navigator, "clipboard", {
      configurable: true, value: { writeText: async (text: string) => { document.body.dataset.copied = text; } },
    }));
    await page.goto("/");
    await page.getByRole("button", { name: "新建文件", exact: true }).click();
    const creating = page.waitForResponse(r => r.url().endsWith("/api/artifacts") && r.request().method() === "POST");
    await page.getByRole("menuitem", { name: /收集表/ }).click();
    id = (await (await creating).json()).id;
    await expect(btn("活动报名")).toBeEnabled();
    checkedControl("工作台","在线文档","收集表");
    await expect(btn("发布与统计")).toBeDisabled();
    await btn("发布与统计").dispatchEvent("click");
    await expect(btn("出题")).toHaveAttribute("aria-pressed", "true");
    checkedGuard("表格", "收集表出题", "发布与统计");
    await expect(btn("删除题目")).toBeDisabled();
    await btn("删除题目").dispatchEvent("click");
    await expect(dialog.getByText("题目大纲 · 1")).toBeVisible();
    checkedGuard("表格", "收集表出题", "删除题目");
    await expect(btn("从表头生成")).toBeDisabled();
    await btn("从表头生成").dispatchEvent("click");
    await expect(dialog.getByLabel("题目标题")).toHaveValue("姓名");
    checkedGuard("表格", "收集表出题", "从表头生成");
    for (const [label, expected] of [["每日打卡","2. 打卡日期"],["意见反馈","2. 建议"],["活动报名","3. 参加场次"]]) {
      await btn(label).click();
      await expect(btn(expected)).toBeVisible();
      mark(label);
    }
    await btn("3. 参加场次").click();
    await expect(dialog.getByLabel("显示条件")).toHaveValue("1");
    await expect(dialog.getByLabel("指定选项")).toHaveValue("参加");
    await expect(dialog.getByLabel("最多选择")).toHaveValue("2");
    await dialog.getByLabel("收集表标题").fill("冬日读书会报名");
    await dialog.getByLabel("填写说明").fill("请按实际到场时间选择场次。");
    await page.screenshot({ path: info.outputPath("designer.png") });
    await btn("＋ 添加题目").click();
    await dialog.getByLabel("题型").selectOption("longText");
    await dialog.getByLabel("题目标题").fill("补充说明");
    await dialog.getByLabel("必填").uncheck();
    await btn("＋ 添加题目").click();
    await btn("删除题目").click();
    await expect(dialog.getByText("题目大纲 · 4")).toBeVisible();
    await btn("填写设置").click();
    await dialog.getByLabel("填写人员名单").fill("respondent，second");
    await dialog.getByLabel("每个账号限填一次").uncheck();
    await dialog.getByLabel("每个账号限填一次").check();
    await dialog.getByLabel("截止时间").fill("2099-12-31T23:55");
    await dialog.getByLabel("结束语").fill("读书会见。");
    await btn("预览").click();
    await expect(dialog.getByText("请按实际到场时间选择场次。")).toBeVisible();
    await expect(dialog.getByRole("group", { name: "补充说明" }).locator("textarea")).toBeVisible();
    await dialog.getByRole("textbox", { name: "姓名" }).fill("预览用户");
    await dialog.getByLabel("不参加", { exact: true }).check();
    await btn("预览结束页").click();
    await expect(dialog.getByText("读书会见。")).toBeVisible();
    await btn("出题").click();
    await btn("保存草稿").click();
    await expect(dialog.getByText(/已保存，暂未开放填写/)).toBeVisible();
    await btn("关闭收集表").click();
    await expect(dialog).toBeHidden();
    await open(page, id);
    await expect(dialog.getByLabel("收集表标题")).toHaveValue("冬日读书会报名");
    await btn("发布与统计").click();
    const link = await dialog.getByLabel("填写链接").inputValue();
    await guest.goto(link);
    await expect(guest.getByText("暂未开放填写")).toBeVisible();
    await btn("发布收集表").click();
    await expect(dialog.getByText("正在收集 · 0 份答卷")).toBeVisible();
    await expect(dialog.locator("svg")).toBeVisible();
    await expect(btn("保存并更新")).toBeDisabled();
    await btn("保存并更新").dispatchEvent("click");
    await expect(dialog.getByText("正在收集 · 0 份答卷")).toBeVisible();
    checkedGuard("表格","收集表统计","保存并更新");
    await btn("出题").click();
    await dialog.getByLabel("填写说明").fill("请按实际到场时间选择场次。期待见到你！");
    await btn("保存并更新").click();
    await expect(dialog.getByLabel("填写链接")).toHaveValue(link);
    await dialog.getByLabel("填写链接").click();
    expect(await dialog.getByLabel("填写链接").evaluate((node: HTMLInputElement) => node.selectionEnd! - node.selectionStart!)).toBe(link.length);
    await btn("复制填写链接").click();
    await expect(page.locator("body")).toHaveAttribute("data-copied",link);
    const popup = page.waitForEvent("popup");
    await dialog.getByRole("link",{name:"打开填写页 ↗"}).click();
    const preview = await popup;
    await expect(preview).toHaveURL(link);
    await expect(preview.getByText("当前账号不在填写名单内")).toBeVisible();
    await preview.close();
    await outsider.goto(link);
    await expect(outsider.getByText("当前账号不在填写名单内")).toBeVisible();
    await guest.reload();
    await expect(guest.getByText(/2099/)).toBeVisible();
    await expect(guest.getByText(/期待见到你/)).toBeVisible();
    await guest.getByRole("button", { name: "提交答卷" }).click();
    await expect(guest.getByRole("alert")).toHaveText("请填写第 1 题");
    await guest.getByRole("textbox", { name: "姓名" }).fill("林晓");
    await guest.getByLabel("参加", { exact: true }).check();
    await guest.getByLabel("上午场").check();
    await guest.getByLabel("不参加", { exact: true }).check();
    await expect(guest.getByLabel("上午场")).toHaveCount(0);
    await guest.getByLabel("参加", { exact: true }).check();
    await expect(guest.getByLabel("上午场")).not.toBeChecked();
    await guest.getByLabel("下午场").check();
    await guest.getByLabel("晚间场").check();
    await expect(guest.getByLabel("上午场")).toBeDisabled();
    expect(await guest.evaluate(() => document.documentElement.scrollWidth)).toBe(390);
    await guest.screenshot({ path: info.outputPath("mobile.png"), fullPage: true });
    await guest.getByRole("button", { name: "提交答卷" }).click();
    await expect(guest.getByText("读书会见。")).toBeVisible();
    await guest.reload();
    await expect(guest.getByText("已提交", { exact: true })).toBeVisible();
    await btn("刷新统计").click();
    await expect(dialog.getByText("正在收集 · 1 份答卷")).toBeVisible();
    await expect(dialog.locator(".collect-meter").filter({ hasText: "下午场" }).locator("b")).toHaveText("1");
    await page.screenshot({ path: info.outputPath("statistics.png") });
    await btn("暂停收集").click();
    await expect(dialog.getByText("暂未开放填写 · 1 份答卷")).toBeVisible();
    await guest.reload();
    await expect(guest.getByText("暂未开放填写")).toBeVisible();
    await btn("查看结果工作表").click();
    await expect(row(page, 1, 2)).toHaveText("林晓");
    await expect(row(page, 1, 4)).toHaveText("下午场、晚间场");
    await expect(row(page, 1, 2)).toHaveAttribute("data-access", "view");
    await row(page, 1, 2).dblclick();
    await expect(page.locator(".ss-grid__editor")).toHaveCount(0);
    for (const label of ["填写链接", "复制填写链接", "打开填写页 ↗", "刷新统计", "查看结果工作表", "暂停收集", "保存并更新"]) checkedControl("表格","收集表统计",label);
    checkedControl("表格","收集表填写","提交答卷");
    mark("出题","填写设置","预览","发布与统计","关闭收集表","＋ 添加题目","收集表标题","填写说明","题型","必填","删除题目","题目标题","保存草稿","发布收集表");
    for (const label of ["填写人员名单","每个账号限填一次","截止时间","结束语"]) checkedControl("表格","收集表设置",label);
    checkedControl("表格","协作","收集表");
  } finally {
    await guest.close(); await outsider.close();
    if (id) await request.delete(root + "/" + id);
  }
});

test("表格按首行出题并将已有收集表转关联到另一工作簿", async ({ page, request, browser }) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要测试身份头");
  test.setTimeout(60000);
  const make = async (title: string) => (await (await request.post(root, { data: { title, kind: "spreadsheet" } })).json()).id;
  const src = await make("报名来源"), dst = await make("结果归档");
  const editor = await browser.newPage({ extraHTTPHeaders: { "x-oo-user": "member" } });
  try {
    await page.goto("/?doc=" + src);
    await row(page, 0, 0).dblclick();
    await page.locator(".ss-grid__editor").fill("城市");
    const sent = page.waitForResponse(r => r.url().endsWith("/transactions") && r.request().method() === "POST");
    await page.locator(".ss-grid__editor").press("Enter");
    expect((await sent).status()).toBe(200);
    await open(page, src);
    await control(page,"从表头生成").click();
    await expect(panel(page).getByLabel("题目标题")).toHaveValue("城市");
    await control(page,"发布收集表").click();
    const link = await panel(page).getByLabel("填写链接").inputValue();
    await editor.goto(link);
    await editor.getByRole("textbox", { name: "城市" }).fill("青岛");
    await editor.getByText("提交答卷").click();
    await expect(editor.getByText("已提交",{exact:true})).toBeVisible();
    await open(page,dst);
    await panel(page).getByLabel("关联已有收集表").selectOption(new URL(link).searchParams.get("fill")!);
    page.once("dialog", d => void d.accept());
    await control(page,"确认关联").click();
    await expect(panel(page).getByLabel("填写链接")).toHaveValue(link);
    await expect(panel(page).getByText("正在收集 · 1 份答卷")).toBeVisible();
    await control(page,"查看结果工作表").click();
    await expect(row(page,1,2)).toHaveText("青岛");
    mark("从表头生成");
    expect((await request.put(root + "/" + dst + "/collaborators/member",{data:{role:"editor"}})).status()).toBe(204);
    await editor.goto("/?doc=" + dst + "&shared=1");
    await editor.getByRole("tab",{name:"协作"}).click();
    await expect(button(editor)).toBeDisabled();
    await button(editor).dispatchEvent("click");
    await expect(panel(editor)).toHaveCount(0);
    checkedControl("表格","协作","收集表");
    checkedGuard("表格","协作","收集表");
  } finally {
    await editor.close();
    await request.delete(root + "/" + src); await request.delete(root + "/" + dst);
  }
});

test("收集表封面、题图、文档筛选与原权限、结束页链接和提交回执", async ({ page, browser, request }, info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要测试身份头");
  test.setTimeout(90000);
  const create = async (kind: string, title: string) => (await (await request.post(root,{data:{kind,title}})).json()).id;
  const file = await create("spreadsheet","周末植物观察 · 报名");
  const doc = await create("document","未公开的观察名单");
  const other = await create("document","未收藏的观察资料");
  const dialog = panel(page);
  const btn = (name:string) => control(page,name);
  const guest = await browser.newPage({ viewport:{width:390,height:844},extraHTTPHeaders:{"x-oo-user":"reader"} });
  const img = async (name:string, expected:string) => {
    const picker = page.waitForEvent("filechooser");
    await btn(name).click();
    await (await picker).setFiles({ name:"event.png", mimeType:"image/png", buffer:images[expected] });
    await expect(dialog.getByRole("img",{name:expected})).toBeVisible();
    await dialog.getByLabel(expected+"说明").fill(expected==="封面"?"周末自然课 · 第 08 期":expected==="题目图片"?"请在签到处领取观察卡。":"请截图保留集合信息。");
  };
  const images: Record<string,Buffer> = {};
  try {
    // Use rendered event cards as local upload fixtures. No external network or photos required.
    for (const [name,caption,detail,bg] of [
      ["封面","城市植物观察日","FIELD NOTES     /     08","#104f45"],
      ["题目图片","09:30   北门集合","集合地点     /     北门服务台","#284e68"],
      ["结束页图片","周六见！","09:30    /    北门服务台","#865124"],
    ]) {
      await page.setContent('<div style="overflow:hidden;position:relative;width:960px;height:280px;background:'+bg+';color:#fff;font:600 54px system-ui;padding:52px;box-sizing:border-box"><div style="font-size:22px;letter-spacing:4px;margin-bottom:32px;color:#f5e7bc">'+detail+'</div>'+caption+'<i style="position:absolute;top:70px;right:70px;width:260px;height:160px;border-radius:100% 0 100% 0;background:#81bc91;transform:rotate(-18deg)"></i><i style="position:absolute;top:25px;right:265px;width:114px;height:182px;border-radius:0 100% 0 100%;background:#d3e9a4"></i></div>');
      images[name] = await page.locator("body > div").screenshot();
    }
    const path = root+"/"+doc;
    expect((await request.patch(path,{data:{starred:true}})).ok()).toBeTruthy();
    expect((await request.put(path+"/views",{data:{enabled:true,expectedVersion:0}})).ok()).toBeTruthy();
    expect((await request.post(path+"/views",{data:{visitId:crypto.randomUUID()}})).ok()).toBeTruthy();
    await open(page,file);
    const bad = page.waitForEvent("filechooser");
    await btn("添加封面").click();
    await (await bad).setFiles({name:"invalid.png",mimeType:"image/png",buffer:Buffer.from("invalid")});
    await expect(dialog.getByRole("alert")).toContainText("无法读取图片");
    for (const name of ["封面","题目图片","结束页图片"]) {
      if (name==="结束页图片") await btn("填写设置").click();
      await img("添加"+name,name);
      await btn("移除"+name).click();
      await expect(dialog.getByLabel(name+"说明")).toHaveCount(0);
      await img("添加"+name,name);
      const before = await dialog.locator('img').last().getAttribute("src");
      const picker = page.waitForEvent("filechooser");
      await btn("更换"+name).click();
      await (await picker).setFiles({name:"alt.png",mimeType:"image/png",buffer:images[name==="封面"?"题目图片":"封面"]});
      await expect(dialog.locator('img').last()).not.toHaveAttribute("src",before!);
      await img("更换"+name,name);
    }
    for (const [tab,name,label,href] of [["填写设置","跳转链接","获取活动手册","https://example.org/guide"],["出题","题目链接","查看活动安排","https://example.org/plan"]]) {
      await btn(tab).click();
      await btn("添加"+name).click();
      await btn("移除"+name).click();
      await expect(dialog.getByLabel(name+"地址")).toHaveCount(0);
      await btn("添加"+name).click();
      await dialog.getByLabel(name+"文字").fill(label);
      await dialog.getByLabel(name+"地址").fill("javascript:alert(1)");
      await btn("发布收集表").click();
      await expect(dialog.getByRole("alert")).toContainText("请检查");
      await dialog.getByLabel(name+"地址").fill(href);
    }
    await dialog.getByLabel("题目标题").fill("参加人姓名");
    const choose = async (trigger:string) => {
      await btn(trigger).click();
      const pick = page.getByRole("dialog",{name:"插入在线文档"});
      const option = pick.getByLabel("未公开的观察名单");
      for (const name of ["最近查看","我的收藏","我的文档","全部"]) {
        await pick.getByRole("button",{name,exact:true}).click();
        await expect(option).toBeVisible();
        await expect(pick.getByLabel("未收藏的观察资料")).toHaveCount(["全部","我的文档"].includes(name)?1:0);
      }
      await pick.getByLabel("搜索在线文档").fill("观察名单");
      await option.check();
      await pick.getByLabel("显示文字").fill("查阅活动资料");
      await pick.getByRole("button",{name:"插入",exact:true}).click();
      await expect(dialog.getByText("查阅活动资料")).toBeVisible();
    };
    await choose("插入在线文档");
    await btn("移除在线文档").click();
    await expect(dialog.getByText("查阅活动资料")).toHaveCount(0);
    await btn("插入在线文档").click();
    const temporary = page.getByRole("dialog",{name:"插入在线文档"});
    await temporary.getByLabel("未收藏的观察资料").check();
    await temporary.getByLabel("显示文字").fill("旧版资料");
    await temporary.getByRole("button",{name:"插入",exact:true}).click();
    await expect(dialog.getByText("旧版资料")).toBeVisible();
    await choose("更换在线文档");
    await expect(dialog.getByText("旧版资料")).toHaveCount(0);
    await btn("保存草稿").click();
    await expect(dialog.getByText(/已保存，暂未开放填写/)).toBeVisible();
    await btn("关闭收集表").click();
    await open(page,file);
    await expect(dialog.getByLabel("封面说明")).toHaveValue("周末自然课 · 第 08 期");
    await expect(dialog.getByLabel("题目图片说明")).toHaveValue("请在签到处领取观察卡。");
    await btn("预览").click();
    await dialog.getByRole("textbox",{name:"参加人姓名"}).fill("预览");
    await btn("预览结束页").click();
    await expect(dialog.getByRole("link",{name:/获取活动手册/})).toHaveAttribute("href","https://example.org/guide");
    await expect(dialog.getByRole("img",{name:"请截图保留集合信息。"})).toBeVisible();
    await btn("返回填写预览").click();
    await expect(dialog.locator("input").first()).toHaveValue("预览");
    await btn("发布收集表").click();
    const link = await dialog.getByLabel("填写链接").inputValue();
    const response = await guest.goto(link);
    expect(response?.ok()).toBe(true);
    await expect(guest.getByRole("img")).toHaveCount(2);
    await expect(guest.getByRole("link",{name:/查看活动安排/})).toHaveAttribute("href","https://example.org/plan");
    const resource = guest.getByRole("link",{name:/查阅活动资料/});
    await expect(resource).toHaveAttribute("href","?doc="+doc+"&shared=1");
    await expect(guest.locator("body")).not.toContainText("未公开的观察名单");
    expect((await guest.request.get(path+"/snapshot")).status()).toBe(403);
    const opening = guest.waitForEvent("popup");
    await resource.click();
    const opened = await opening;
    await expect(opened.locator(".viewer-error")).toBeVisible();
    await expect(opened.locator("body")).not.toContainText("未公开的观察名单");
    expect((await request.put(path+"/collaborators/reader",{data:{role:"viewer"}})).ok()).toBe(true);
    await opened.reload();
    await expect(opened.locator(".document-reader header")).toContainText("未公开的观察名单");
    await opened.close();
    await guest.getByRole("textbox",{name:"参加人姓名"}).fill("林晓");
    expect(await guest.evaluate(() => document.documentElement.scrollWidth)).toBe(390);
    await guest.screenshot({path:info.outputPath("rich-mobile.png"),fullPage:true});
    await guest.getByText("提交答卷").click();
    for (let pass=0; pass<2; pass++) {
      if (pass) await guest.reload();
      await expect(guest.getByRole("heading",{name:"已提交"})).toBeVisible();
      await expect(guest.getByRole("img",{name:"请截图保留集合信息。"})).toBeVisible();
      await expect(guest.getByRole("link",{name:/获取活动手册/})).toHaveAttribute("rel","noopener noreferrer");
      await expect(guest.getByRole("link",{name:/查阅活动资料/})).toHaveCount(0);
    }
    await guest.screenshot({path:info.outputPath("rich-ending.png"),fullPage:true});
    await guest.context().route("https://example.org/guide",r=>r.fulfill({body:"guide"}));
    const popup = guest.waitForEvent("popup");
    await guest.getByRole("link",{name:/获取活动手册/}).click();
    const destination = await popup;
    await expect(destination).toHaveURL("https://example.org/guide");
    expect(await destination.evaluate(()=>window.opener===null)).toBe(true);
    await destination.close();
    await btn("刷新统计").click();
    await expect(dialog.getByText("正在收集 · 1 份答卷")).toBeVisible();
    mark("添加封面","添加题目图片","添加题目链接");
    for (const name of ["添加结束页图片","添加跳转链接"]) checkedControl("表格","收集表设置",name);
    for (const name of ["封面","题目图片","结束页图片"]) {
      const area = name==="结束页图片"?"收集表设置 · 插入后":"收集表出题 · 插入后";
      for (const label of ["移除"+name,"更换"+name,name+"说明"]) checkedControl("表格",area,label);
    }
    for (const name of ["题目链接","跳转链接"]) {
      for (const label of ["移除"+name,name+"地址",name+"文字"]) checkedControl("表格",name==="跳转链接"?"收集表设置 · 插入后":"收集表出题 · 插入后",label);
    }
    mark("插入在线文档");
    for (const label of ["更换在线文档","移除在线文档"]) checkedControl("表格","收集表出题 · 插入后",label);
    for (const name of ["最近查看","我的收藏","我的文档","全部","搜索在线文档","显示文字","插入"]) checkedControl("表格","收集表出题 · 在线文档",name);
  } finally {
    await guest.close();
    for (const id of [file,doc,other]) await request.delete(root+"/"+id);
  }
});

test("常用题库逐题插入，电话邮箱校验，下拉选择、五星评分与结果统计", async ({ page, browser, request }, info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需要测试身份头");
  test.setTimeout(60000);
  const id = (await (await request.post(root, {data:{kind:"spreadsheet",title:"自然课堂反馈"}})).json()).id;
  const guest = await browser.newPage({ viewport:{width:390,height:844},extraHTTPHeaders:{"x-oo-user":"visitor"} });
  const dialog = panel(page), btn = (name:string) => control(page,name);
  try {
    await open(page,id);
    for (const [title,kind] of [["姓名","text"],["所在部门","text"],["参加日期","date"],["意见与建议","longText"],
      ["联系电话","phone"],["电子邮箱","email"],["到场时段","dropdown"],["满意度评分","rating"]]) {
      await btn("常用题库").click();
      await expect(btn("常用题库")).toHaveAttribute("aria-expanded","true");
      await btn("插入"+title).click();
      await expect(dialog.getByLabel("题目标题")).toHaveValue(title);
      await expect(dialog.getByLabel("题型")).toHaveValue(kind);
      await expect(btn("常用题库")).toHaveAttribute("aria-expanded","false");
      checkedControl("表格","收集表出题 · 常用题库","插入"+title);
      if (["text","date","longText"].includes(kind)) await btn("删除题目").click();
    }
    mark("常用题库");
    await btn("发布收集表").click();
    const link = await dialog.getByLabel("填写链接").inputValue();
    for (const [name,score] of [["林晓",4],["李辰",5]] as const) {
      const answer = name === "林晓" ? guest : await browser.newPage();
      try {
        await answer.goto(link);
        const submit = answer.getByRole("button",{name:"提交答卷"});
        await answer.getByRole("textbox",{name:"姓名"}).fill(name);
        const phone = answer.getByRole("textbox",{name:"联系电话"});
        await phone.fill("123");
        await submit.click();
        await expect(answer.getByRole("alert")).toContainText("7 至 15 位");
        await phone.fill("010-12345678");
        const email = answer.getByRole("textbox",{name:"电子邮箱"});
        await email.fill("guest@example");
        await submit.click();
        await expect(answer.getByRole("alert")).toContainText("邮箱地址");
        await email.fill("guest@example.org");
        await answer.getByRole("combobox",{name:"到场时段"}).selectOption("下午");
        await answer.getByRole("radio",{name:score+" 分"}).check();
        if (answer === guest) await answer.screenshot({path:info.outputPath("rich-rating.png"),fullPage:true});
        await submit.click();
        await expect(answer.getByRole("heading",{name:"已提交"})).toBeVisible();
      } finally { if (answer !== guest) await answer.close(); }
    }
    await btn("刷新统计").click();
    await expect(dialog.getByText("平均评分 4.5 / 5")).toBeVisible();
    await expect(dialog.locator(".collect-meter").filter({hasText:"下午"}).locator("b")).toHaveText("2");
    await btn("出题").click();
    await expect(btn("常用题库")).toBeDisabled();
    await btn("常用题库").dispatchEvent("click");
    await expect(dialog.locator(".collect-bank")).toHaveCount(0);
    checkedGuard("表格","收集表出题","常用题库");
    await btn("发布与统计").click();
    await btn("查看结果工作表").click();
    await expect(row(page,1,3)).toHaveText("010-12345678");
    await expect(row(page,1,6)).toHaveText("4");
  } finally {
    await guest.close();
    await request.delete(root+"/"+id);
  }
});

test("提醒未交人员、改答撤回隐藏值、旧窗口冲突和收集人通知跳转统计", async ({page,browser,request},info) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1","需要测试身份头");
  test.setTimeout(90000);
  const id=(await (await request.post(root,{data:{title:"内部结果工作簿",kind:"spreadsheet"}})).json()).id;
  const member=await browser.newContext({viewport:{width:390,height:844},extraHTTPHeaders:{"x-oo-user":"responding"}});
  const guest=await member.newPage(), parallel=await member.newPage();
  const dialog=panel(page), btn=(label:string)=>control(page,label);
  const notification=async (target:Page) => {
    await target.goto("/");
    await target.getByRole("button",{name:"协作通知",exact:true}).click();
    return target.getByRole("dialog",{name:"协作通知"});
  };
  try {
    await open(page,id);
    await btn("活动报名").click();
    await dialog.getByLabel("收集表标题").fill("春季交流会报名");
    await btn("填写设置").click();
    await dialog.getByLabel("允许填写者提交后修改答卷").check();
    await dialog.getByLabel("收到或修改答卷时通知我").check();
    await dialog.getByLabel("提醒未填写人员").check();
    await expect(dialog.getByLabel("提醒周期")).toHaveValue("once");
    await btn("发布收集表").click();
    await expect(dialog.getByRole("alert")).toContainText("请先指定");
    await dialog.getByLabel("填写人员名单").fill("responding，waiting");
    await dialog.getByLabel("首次提醒时间").fill("2026-01-01T09:30");
    await dialog.getByLabel("截止时间").fill("2025-12-30T09:30");
    await btn("发布收集表").click();
    await expect(dialog.getByRole("alert")).toContainText("必须早于");
    await dialog.getByLabel("截止时间").fill("2099-12-31T23:55");
    await dialog.getByLabel("提醒周期").selectOption("daily");
    await dialog.getByLabel("提醒周期").selectOption("weekly");
    await dialog.getByLabel("首次提醒时间").evaluate(el => el.scrollIntoView({block:"center"}));
    await page.screenshot({path:info.outputPath("rules.png")});
    await btn("发布收集表").click();
    const link=await dialog.getByLabel("填写链接").inputValue();
    await btn("填写设置").click();
    await expect(dialog.getByLabel("提醒周期")).toHaveValue("weekly");
    await expect(dialog.getByLabel("首次提醒时间")).toHaveValue("2026-01-01T09:30");
    const inbox=await notification(guest);
    const reminder=inbox.getByRole("link",{name:/春季交流会报名/});
    await expect(reminder).toContainText("提醒你填写收集表");
    await expect(reminder).not.toContainText("内部结果工作簿");
    await expect(reminder).toHaveAttribute("href","?fill="+new URL(link).searchParams.get("fill"));
    await reminder.click();
    await expect(guest).toHaveURL(link);
    await guest.getByRole("textbox",{name:"姓名"}).fill("林晓");
    await guest.getByLabel("参加",{exact:true}).check();
    await guest.getByLabel("上午场").check();
    await guest.getByText("提交答卷").click();
    await expect(guest.getByRole("heading",{name:"已提交"})).toBeVisible();
    const modify=(p:Page)=>p.getByRole("button",{name:"修改答卷",exact:true});
    await expect(modify(guest)).toBeVisible();
    await guest.screenshot({path:info.outputPath("receipt.png"),fullPage:true});
    await modify(guest).click();
    await expect(guest.getByLabel("上午场")).toBeChecked();
    await guest.getByRole("textbox",{name:"姓名"}).fill("不应提交");
    await guest.getByText("取消修改").click();
    await expect(modify(guest)).toBeVisible();
    await parallel.goto(link);
    for (const p of [guest,parallel]) {
      await modify(p).click();
      await expect(p.getByRole("textbox",{name:"姓名"})).toHaveValue("林晓");
      await expect(p.getByLabel("上午场")).toBeChecked();
    }
    await guest.getByRole("textbox",{name:"姓名"}).fill("林晓晓");
    await guest.getByLabel("不参加",{exact:true}).check();
    await expect(guest.getByLabel("上午场")).toHaveCount(0);
    await guest.screenshot({path:info.outputPath("revise.png"),fullPage:true});
    await guest.getByText("保存修改").click();
    await expect(guest.getByRole("heading",{name:"已更新答卷"})).toBeVisible();
    await parallel.getByText("保存修改").click();
    await expect(parallel.getByRole("alert")).toContainText("未覆盖已有答案");
    await guest.reload();
    await modify(guest).click();
    await expect(guest.getByRole("textbox",{name:"姓名"})).toHaveValue("林晓晓");
    await expect(guest.getByLabel("不参加",{exact:true})).toBeChecked();
    expect((await (await member.request.get(root+"/notifications")).json()).items).toEqual([]);
    expect((await member.request.get(root+"/"+id+"/snapshot")).status()).toBe(403);
    const owner=await notification(page);
    const notices=owner.getByRole("link").filter({hasText:"内部结果工作簿"});
    await expect(notices.filter({hasText:"提交了答卷"})).toHaveCount(1);
    await expect(notices.filter({hasText:"修改了答卷"})).toHaveCount(1);
    await expect(owner).not.toContainText("林晓晓");
    await page.screenshot({path:info.outputPath("notice.png")});
    await notices.filter({hasText:"修改了答卷"}).click();
    await expect(dialog.getByText("正在收集 · 1 份答卷")).toBeVisible();
    await expect(dialog.locator(".collect-meter").filter({hasText:"上午场"}).locator("b")).toHaveText("0");
    await btn("填写设置").click();
    await dialog.getByLabel("允许填写者提交后修改答卷").uncheck();
    await dialog.getByLabel("提醒未填写人员").uncheck();
    await dialog.getByLabel("收到或修改答卷时通知我").uncheck();
    await btn("保存并更新").click();
    await expect(dialog.getByText("正在收集 · 1 份答卷")).toBeVisible();
    await guest.getByText("保存修改").click();
    await expect(guest.getByRole("alert")).toContainText("未覆盖已有答案");
    await guest.reload();
    await expect(guest.getByRole("heading",{name:"已提交"})).toBeVisible();
    await expect(modify(guest)).toHaveCount(0);
    await btn("查看结果工作表").click();
    await expect(row(page,1,2)).toHaveText("林晓晓");
    await expect(row(page,1,4)).toHaveText("");
    for (const label of ["允许填写者提交后修改答卷","收到或修改答卷时通知我","提醒未填写人员"]) checkedControl("表格","收集表设置",label);
    for (const label of ["首次提醒时间","提醒周期"]) checkedControl("表格","收集表设置 · 提醒",label);
    checkedControl("表格","收集表填写 · 回执","修改答卷");
    for (const label of ["取消修改","保存修改"]) checkedControl("表格","收集表填写 · 改答",label);
  } finally {
    await member.close();
    await request.delete(root+"/"+id);
  }
});

test("重复填写时逐份改答，取消修改保留另一份草稿，统计只计算原来两份", async ({ page,browser,request }) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1","需要测试身份头");
  test.setTimeout(60000);
  const id=(await (await request.post(root,{data:{title:"来访登记",kind:"spreadsheet"}})).json()).id;
  const guest=await browser.newPage({extraHTTPHeaders:{"x-oo-user":"multi-user"}});
  const input=()=>guest.getByRole("textbox",{name:"姓名"});
  try {
    await open(page,id);
    await control(page,"填写设置").click();
    await panel(page).getByLabel("每个账号限填一次").uncheck();
    await panel(page).getByLabel("允许填写者提交后修改答卷").check();
    await control(page,"发布收集表").click();
    await guest.goto(await panel(page).getByLabel("填写链接").inputValue());
    for (const name of ["第一次","第二次"]) {
      await expect(input()).toHaveValue("");
      await input().fill(name);
      await guest.getByText("提交答卷").click();
      await guest.getByText("再填一份").click();
      await expect(guest.getByRole("button",{name:"修改答卷"})).toHaveCount(name==="第一次"?1:2);
    }
    checkedControl("表格","收集表填写 · 回执","再填一份");
    await input().fill("第三份草稿");
    const first = guest.locator(".collect-mine > div").filter({hasText:"第 1 份"});
    await first.getByText("修改答卷").click();
    await expect(input()).toHaveValue("第一次");
    await guest.getByText("取消修改").click();
    await expect(input()).toHaveValue("第三份草稿");
    let release!: () => void;
    const held = new Promise<void>(done => { release=done; });
    await guest.route("**/responses/*", async route => { await held; await route.continue(); }, {times:1});
    await first.getByText("修改答卷").click();
    try {
      await expect(guest.getByRole("status")).toContainText("正在读取你的答卷");
      await expect(input()).toHaveCount(0);
    } finally { release(); }
    await expect(input()).toHaveValue("第一次");
    await input().fill("更正第一份");
    await guest.getByText("保存修改").click();
    await expect(guest.getByRole("heading",{name:"已更新答卷"})).toBeVisible();
    await expect(guest.getByRole("button",{name:"修改答卷"})).toHaveCount(2);
    await control(page,"刷新统计").click();
    await expect(panel(page).getByText("正在收集 · 2 份答卷")).toBeVisible();
    await control(page,"查看结果工作表").click();
    await expect(row(page,1,2)).toHaveText("更正第一份");
    await expect(row(page,2,2)).toHaveText("第二次");
    await expect(row(page,3,2)).toHaveText("");
  } finally { await guest.close(); await request.delete(root+"/"+id); }
});

test("多条件分支重开、改答清空隐藏值，服务端按实际分支验必填", async ({page,request}) => {
  const {id} = await (await request.post(root, {data:{title:"条件收集",kind:"spreadsheet"}})).json();
  try {
    await open(page,id);
    const dialog = panel(page);
    const btn = (s: string) => control(page, s);
    await btn("活动报名").click();
    await btn("＋ 添加题目").click();
    await dialog.getByLabel("题目标题").fill("集合点");
    await dialog.getByLabel("显示条件").selectOption("1");
    await btn("添加条件").click();
    await dialog.getByRole("combobox", {name:"条件 2",exact:true}).selectOption("2");
    await dialog.getByLabel("选项 2").selectOption("上午场");
    await dialog.getByLabel("条件组合").selectOption("any");
    await btn("预览").click();
    await dialog.getByLabel("参加", {exact:true}).check();
    await expect(dialog.getByRole("textbox",{name:"集合点"})).toBeVisible();
    await btn("出题").click();
    await btn("4. 集合点").click();
    await dialog.getByLabel("条件组合").selectOption("all");
    await btn("发布收集表").click();
    const link = await dialog.getByLabel("填写链接").inputValue();
    // A published form opens on its results tab after management data loads.
    // Until then a click on the default tab must not be lost.
    let release!: () => void;
    const pending = new Promise<void>(resolve => { release = resolve; });
    await page.route("**/api/artifacts/" + id + "/collection", async route => {
      await pending;
      await route.continue();
    });
    try {
      await open(page,id);
      await expect(btn("出题")).toBeDisabled();
    } finally { release(); }
    await btn("出题").click();
    await btn("4. 集合点").click();
    await expect(dialog.getByLabel("选项 2")).toHaveValue("上午场");
    await expect(dialog.getByLabel("条件组合")).toHaveValue("all");
    await page.goto(link);
    await page.getByRole("textbox",{name:"姓名"}).fill("小林");
    await page.getByLabel("参加",{exact:true}).check();
    const field = page.getByRole("textbox",{name:"集合点"});
    await expect(field).toHaveCount(0);
    await page.getByLabel("上午场").check();
    await field.fill("东门");
    await page.getByLabel("不参加",{exact:true}).check();
    await expect(field).toHaveCount(0);
    await page.getByLabel("参加",{exact:true}).check();
    await page.getByLabel("上午场").check();
    await expect(field).toHaveValue("");
    await page.getByRole("button",{name:"提交答卷"}).click();
    await expect(page.getByRole("alert")).toHaveText("请填写第 4 题");
    await page.getByLabel("上午场").uncheck();
    await page.getByLabel("下午场").check();
    await page.getByRole("button",{name:"提交答卷"}).click();
    await expect(page.getByText("已提交",{exact:true})).toBeVisible();
  } finally { await request.delete(root + "/" + id); }
});
