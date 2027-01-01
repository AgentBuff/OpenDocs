import { actorHeaders, actorSession, signInAs } from "./support/officeIdentity.js";
import { select as selectDocumentText } from "./support/formattedDocument.js";
import { outlineFixture } from "./support/outlineFixture.js";
import {pdfButton,uploadPdf,pdfRoot,selectPdfText} from "./support/pdfFixture.js";
import { offlineEditors } from "./support/offlineDraft.js";
import { create, prepare, commit, editor } from "./support/offlineEditors.js";
import { checkedControl } from "./support/toolbarChecks.js";
import { randomUUID } from "node:crypto";
import { insertFixture } from "./support/insertFixture.js";
import { pivotFixture } from "./support/pivotFixture.js";
import { mediaPng } from "./support/mediaFixture.js";
import { expect, test, type Locator } from "@playwright/test";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, basename } from "node:path";
import { createDocumentFixture, deleteFixture, openDocument, readArtifactRevision } from "./support/fixtures.js";

const surfaces = [
  { kind: "document", name: "文档", toolbar: ".doc-ribbon__card", tabs: ["开始", "插入", "页面", "引用", "审阅", "视图", "效率工具", "公文助手", "转换与图片"] },
  { kind: "spreadsheet", name: "表格", toolbar: ".ssr [role=toolbar]", tabs: ["开始", "插入", "数据", "公式", "协作", "视图", "效率工具", "常用工具"] },
  { kind: "presentation", name: "幻灯片", toolbar: ".pptr [role=toolbar]", tabs: ["开始", "插入", "美化", "切换", "动画", "放映", "审阅", "视图", "效率工具", "模板与导出"] },
  { kind: "mindmap", name: "思维导图", toolbar: ".mm-toolbar", tabs: [] },
  { kind: "whiteboard", name: "白板", toolbar: ".wb-dock", tabs: [] },
];

async function controls(area: Locator) {
  await expect(area).toBeVisible();
  return area.locator("button:visible, a[href]:visible, input[type=file][aria-label=附件]:visible, input:not([type=file]):not(.wb-targets input):not(.ss-link-targets input):visible, textarea:visible, select:visible, [role=combobox]:visible").evaluateAll(elements =>
    elements.map(el => {
      const label = (el.matches(".collect-settings textarea, .st-edit textarea, .wb-diagram-settings select") && el.closest("label")?.firstChild?.textContent)
        || (el.matches(".st-cell-editor label button, .ab-ask-agent-btn") && el.textContent) || (el.matches(".ssr__fn-option, .create-menu__item, .create-menu__upload-row") && el.querySelector("strong")?.textContent) || el.getAttribute("aria-label") || el.getAttribute("title") || el.closest("label")?.textContent || el.textContent || el.getAttribute("placeholder");
      return {
        label: label?.trim().replace(/\s+/g, " ") || "未命名",
        disabled: el.matches(":disabled, [aria-disabled=true]"),
      };
    }),
  );
}

test("inventory desktop toolbars without changing content when switching tabs or opening menus", async ({ request, page, browser, baseURL }, info) => {
  test.setTimeout(240_000);
  await page.setViewportSize({ width: 1440, height: 960 });
  const rows: string[] = [];
  const inventory: { editor: string; area: string; position: number; label: string; disabled: boolean }[] = [];
  const errors: string[] = [];
  const recordArt = async (area:string, parent:Locator) => {
    await parent.getByLabel("艺术字形状",{exact:true}).click();
    const name=area+" · 艺术字形状";
    const panel=page.getByRole("menu",{name,exact:true});
    await expect(panel.getByRole("menuitem")).toHaveCount(34);
    await recorder("文档")(name,panel);
    await page.keyboard.press("Escape");
    await expect(panel).toBeHidden();
  };
  page.on("pageerror", error => errors.push(error.message));
  const recorder = (editor: string) => async (name: string, area: Locator, labelsToRecord?: readonly string[]) => {
    const options = (editor === "工作台" && name.startsWith("高级搜索 · ")) || (editor === "文档" && ["字体设置 · 字形","字体设置 · 预设字号","字体设置 · 下划线线型","字体设置 · 间距方式","字体设置 · 间距单位","制表位 · 位置单位","制表位 · 默认单位","拼音指南 · 声调"].includes(name))
      ? await area.locator("option").evaluateAll(elements => elements.map(option => ({
          label: option.textContent?.trim() || "未命名", disabled: option.matches(":disabled"),
        })))
      : await controls(area);
    if (name === "顶栏") {
      for (const item of options) item.label = item.label.replace(/^当前账号 .+，租户 .+$/, "当前账号与租户");
    }
    if (name === "拼音指南 · 上方注音") {
      const reading = options.find(item => item.label.endsWith(" 的读音 1"));
      if (reading) reading.label="逐字读音";
    }
    if (name === "透视表多选筛选") {
      const choice = options.find(item => item.label.startsWith("选择取值 "));
      if (choice) choice.label = "勾选筛选项";
    }
    if (editor==="PDF" && name==="批注") {
      for (const item of options) if(item.label.startsWith("查看原文 ")) item.label="查看原文";
    }
    if (name === "分享与授权") {
      for (const item of options) {
        if (item.label === "选择成员 design-01") item.label = "选择成员条目";
        if (item.label === "转交所有权给 design-01") item.label = "转交所有权";
        if (item.label === "移除 design-01") item.label = "移除成员";
        if (item.label === "调整权限 design-01") item.label = "调整权限";
      }
    }
    if (editor === "工作台" && name === "文件夹条目") {
      for (const item of options) item.label = item.label.replace(/^(打开文件夹|管理文件夹) .+$/, "$1");
    }
    const items = options.filter((item, index) => {
      if (name === "通知中心" && item.label === "标记已读" && options.findIndex(row => row.label === item.label) !== index) return false;
      return !labelsToRecord || labelsToRecord.includes(item.label);
    });
    if (editor === "工作台" && (name === "按类型筛选" || name === "视图范围")) {
      for (const item of items) item.label = item.label.replace(/\s*(?:\(\d+\)|\d+)$/, "");
    }
    expect(items.length, editor + name).toBeGreaterThan(0);
    expect(items.filter(item => item.label === "未命名"), editor + name).toEqual([]);
    // Capture mutually exclusive states in the same area without reusing a control position.
    const offset = inventory.filter(item => item.editor === editor && item.area === name).length;
    const labels = items.map((item, index) => {
      inventory.push({ editor, area: name, position: offset + index + 1, ...item });
      const text = item.label.replaceAll("|", "｜");
      return (text.includes("、") ? "「" + text + "」" : text) + (item.disabled ? "ᵈ" : "");
    });
    rows.push(`| ${editor} | ${name} | ${labels.length} | ${labels.join("、")} |`);
  };
  const reviewControls = async (editor: string) => {
    const record = recorder(editor);
    const panel = page.getByRole("complementary", { name: editor + "评论" });
    await page.getByRole("button", { name: editor + "评论列表" }).click();
    await expect(panel.getByText("暂无待处理评论")).toBeVisible();
    await expect(panel.getByText("添加评论")).toBeVisible();
    await record("评论列表", panel);
    await panel.getByText("添加评论").click();
    await expect(panel.getByLabel("评论内容")).toBeVisible();
    await record("新建评论", panel);
    await panel.getByLabel("评论内容").fill("检查评论位置");
    await panel.getByText("发送评论").click();
    await expect(panel.getByLabel("回复内容")).toBeEnabled();
    await record("评论讨论", panel);
    await panel.getByText("解决评论").click();
    await expect(panel.getByText("重新打开")).toBeEnabled();
    await record("已解决评论", panel);
    await panel.getByLabel("关闭评论").click();
  };
  for (const surface of surfaces) {
    const response = await request.post("http://127.0.0.1:8788/api/artifacts", {
      data: { kind: surface.kind, title: "E2E toolbar inventory" },
    });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json() as { id: string };
    const record = recorder(surface.name);
    const palette = async (name:string, popup:Locator) => {
      await record(name,popup);
      if(name.endsWith("文字高亮")){
        await popup.getByRole("menuitem",{name:"扩展色板"}).click();
        const options=await controls(popup);
        await record(name,popup,options.map(o=>o.label).filter(label=>label!=="无颜色"));
      }
      await popup.getByRole("menuitem",{name:"更多颜色"}).click();
      const custom=popup.getByRole("group",{name:"自定义颜色",exact:true});
      await record(name,custom);
      await custom.getByRole("button",{name:"取消"}).click();
      await expect(custom).toBeHidden();
    };
    const menu = async (trigger: string, name: string, panel: string) => {
      await page.getByRole("button", { name: trigger, exact: true }).click();
      const popup = page.locator(panel);
      if(surface.kind==="document"&&/ · (底纹颜色|字体颜色|文字高亮)$/.test(name))await palette(name,popup);
      else await record(name, popup);
      await page.keyboard.press("Escape");
      await expect(popup).toBeHidden();
    };
    try {
      await page.goto(`/?doc=${id}`);
      const toolbar = page.locator(surface.toolbar);
      await expect(toolbar).toBeVisible();
      if (surface.kind === "document") await page.locator(".block-row__content").first().click();
      if (surface.kind === "presentation") await expect(page.getByRole("button", { name: "创建首张幻灯片", exact: true })).toBeEnabled();
      if (surface.kind === "spreadsheet") await page.locator("[data-cell='0:0']").click();
      const revision = await readArtifactRevision(request, id);
      await record("顶栏", page.locator("main > header, header.editor__topbar, header.mm-header, header.wb-header, header.presentation-studio__header").first());
      await menu("选择配色（当前为纯净白）", "顶栏 · 主题外观", ".oo-theme-switcher__menu");
      const sharePanel = async () => {
        const grant = "http://127.0.0.1:8788/api/artifacts/" + id + "/collaborators/design-01";
        expect((await request.put(grant, { data: { role: "viewer" } })).ok()).toBeTruthy();
        await page.getByRole("button", { name:"分享", exact:true }).click();
        const sharing = page.locator("aside.document-share");
        await expect(sharing.getByRole("button",{name:"移除 design-01"})).toBeVisible();
        await sharing.getByRole("button",{name:"分享二维码"}).click();
        await expect(sharing.getByRole("img")).toBeVisible();
        await sharing.getByRole("button",{name:"选择成员",exact:true}).click();
        await sharing.getByLabel("搜索成员").fill("design-01");
        await expect(sharing.getByRole("button",{name:"选择成员 design-01"})).toBeVisible();
        await record("分享与授权", sharing);
        await sharing.getByRole("button", { name: "安全设置", exact: true }).click();
        const security = sharing.getByRole("dialog", { name: "安全设置" });
        await security.getByLabel("开启文件水印").check();
        await record("安全设置", security);
        await security.getByRole("button", { name: "取消", exact: true }).click();
        await expect(security).toBeHidden();
        await sharing.getByRole("button",{name:"转交所有权给 design-01"}).click();
        const ownership = sharing.getByRole("dialog",{name:"转交所有权"});
        await expect(ownership.getByRole("checkbox")).toBeVisible();
        await record("转交所有权", ownership);
        await ownership.getByRole("button",{name:"取消转交"}).click();
        await expect(ownership).toBeHidden();
        await sharing.getByRole("button",{name:"关闭",exact:true}).click();
        await expect(sharing).toBeHidden();
        expect((await request.delete(grant)).ok()).toBeTruthy();
      };
      if (surface.kind !== "spreadsheet") await sharePanel();
      if (surface.tabs.length) {
        const tabs = page.getByRole("tablist").first().getByRole("tab");
        await expect(tabs).toHaveText(surface.tabs);
        for (const label of surface.tabs) {
          const tab = page.getByRole("tab", { name: label, exact: true });
          await tab.click();
          await expect(tab).toHaveAttribute("aria-selected", "true");
          const wideGallery = surface.kind === "document" && label === "开始";
          if (wideGallery) await page.setViewportSize({ width: 1920, height: 960 });
          await record(label, toolbar);
          if (wideGallery) await page.setViewportSize({ width: 1440, height: 960 });
          if (surface.kind === "document" && (label === "开始" || label === "效率工具")) {
            if (label === "效率工具") await menu("插件", "效率工具 · 插件", '[role=menu][aria-label="插件"]');
            await toolbar.getByRole("button", { name: "全文调整", exact: true }).click();
            const adjustment = page.getByRole("menu", { name: "全文调整", exact: true });
            await record(label + " · 全文调整", adjustment);
            for (const name of ["一键删除", "段落处理"]) {
              await adjustment.getByRole("menuitem", { name, exact: true }).click();
              const options = page.getByRole("menu", { name, exact: true });
              await record(label + " · 全文调整 · " + name, options);
            }
            await page.keyboard.press("Escape");
            await expect(adjustment).toBeHidden();
            await toolbar.getByRole("button", { name: "快捷工具", exact: true }).click();
            const actions = page.getByRole("menu", { name: "快捷工具", exact: true });
            await record(label + " · 批量处理图片", actions, ["批量图片下载", "批量图片重命名", "批量图片加水印", "批量图片压缩"]);
            await page.keyboard.press("Escape");
            await expect(actions).toBeHidden();
          }
          if (surface.kind === "document" && label === "页面") {
            await toolbar.getByRole("button", { name: "页面设置", exact: true }).click();
            const setup = page.locator(".page-setup-panel");
            await record("页面设置 · 批量入口", setup, ["批量设置"]);
            await setup.getByRole("button",{name:"批量设置",exact:true}).click();
            await record("页面设置 · 批量操作", setup, ["确认全部设置","取消全部设置"]);
            await setup.getByRole("button",{name:"取消全部设置",exact:true}).click();
            const grid = page.getByRole("group", { name: "文档网格" });
            await grid.getByRole("combobox", { name: "网格类型" }).click();
            const types = page.getByRole("listbox", { name: "网格类型" });
            await record("页面设置 · 网格类型", types);
            await types.getByRole("option", { name: "指定行和字符网格" }).click();
            await record("页面 · 文档网格", grid);
            await page.keyboard.press("Escape");
            await expect(grid).toBeHidden();
            await menu("分栏", "页面 · 分栏", '[role=menu][aria-label="分栏"]');
            await menu("页面底纹", "页面 · 底纹", '[role=menu][aria-label="页面底纹"]');
            await toolbar.getByRole("button", { name: "水印", exact: true }).click();
            const watermark = page.getByRole("dialog", { name: "文档水印" });
            await record("页面 · 水印", watermark);
            await watermark.getByRole("button", { name: "关闭" }).click();
            await expect(watermark).toBeHidden();
            await menu("页码", "页面 · 页码", '[role=menu][aria-label="页码"]');
            await toolbar.getByRole("button", { name: "页眉页脚", exact: true }).click();
            const items = page.getByRole("menu", { name: "页眉页脚", exact: true });
            await record("页面 · 页眉页脚", items);
            await items.getByRole("menuitem", { name: "插入 / 编辑页眉" }).click();
            const section = page.getByRole("complementary", { name: "页眉页脚与注释" });
            await record("页眉页脚设置", section.locator(".section-settings"));
            await section.getByLabel("关闭页眉页脚与注释").click();
            await expect(section).toBeHidden();
          }
          if (surface.kind === "document" && label === "引用") {
            await toolbar.getByRole("button", { name: "自定义目录", exact: true }).click();
            const dialog = page.getByRole("dialog", { name: "设置目录" });
            await record("引用 · 设置目录", dialog);
            await dialog.getByRole("button", { name: "关闭" }).click();
            await expect(dialog).toBeHidden();
          }
          if (surface.kind === "document" && label === "转换与图片") {
            await toolbar.getByRole("button", { name: "全部背景" }).click();
            const gallery = page.getByRole("dialog", { name: "全部背景" });
            await record("转换与图片 · 全部背景", gallery);
            await page.keyboard.press("Escape");
            await expect(gallery).toBeHidden();
            await toolbar.getByRole("button", { name: "个性装扮" }).click();
            const panel = page.getByRole("complementary", { name: "个性装扮" });
            await record("个性装扮", panel);
            await panel.getByRole("button", { name: "关闭个性装扮" }).click();
            await expect(panel).toBeHidden();
          }
          if (surface.kind === "document" && label === "视图") {
            await toolbar.getByRole("button", { name: "分页预览", exact: true }).click();
            const preview = page.getByRole("dialog", { name: "分页预览" });
            await expect(preview.getByRole("status")).toHaveText("第 1 / 1 页");
            await record("分页预览", preview);
            await preview.getByRole("button", { name: "关闭", exact: true }).click();
            await expect(preview).toBeHidden();
            await menu("主题外观：纯净白", "视图 · 主题外观", '[role=menu][aria-label="主题外观"]');
            await toolbar.getByRole("button", { name: "偏好设置" }).click();
            const prefs = page.getByRole("dialog", { name: "偏好设置" });
            await record("偏好设置 · 主题外观", prefs.getByRole("radiogroup", { name: "主题外观" }));
            const options = (await controls(prefs)).filter(item => !["纯净白", "深邃黑", "柔光暖"].includes(item.label));
            await record("偏好设置", prefs, options.map(item => item.label));
            await prefs.getByRole("button", { name: "关闭" }).click();
            await expect(prefs).toBeHidden();
          }
          if (surface.kind === "spreadsheet") {
            if (label === "协作") {
              const reviews = page.getByRole("complementary", { name: "表格批注" });
              await toolbar.getByRole("button", { name: "批注列表" }).click();
              await expect(reviews.getByText("暂无待处理批注")).toBeVisible();
              await record("批注列表", reviews);
              await reviews.getByText("添加批注").click();
              await expect(reviews.getByLabel("批注内容")).toBeVisible();
              await record("新建批注", reviews);
              await reviews.getByLabel("批注内容").fill("检查批注操作");
              await reviews.getByText("发送批注").click();
              await expect(reviews.getByRole("article")).toContainText("检查批注操作");
              await record("批注讨论", reviews);
              await reviews.getByText("解决批注").click();
              await expect(reviews.getByText("这条批注已解决")).toBeVisible();
              await record("已解决批注", reviews);
              await reviews.getByText("重新打开").click();
              await expect(reviews.getByText("解决批注")).toBeVisible();
              await reviews.getByLabel("关闭批注").click();
              await toolbar.getByRole("button", { name: "插入批注" }).click();
              await reviews.getByLabel("批注内容").fill("同一格的另一项讨论");
              await reviews.getByText("发送批注").click();
              await expect(reviews.getByRole("article")).toContainText("同一格的另一项讨论");
              await reviews.getByLabel("关闭批注").click();
              await page.locator("[data-cell='0:0']").click();
              const preview = page.getByRole("region", { name: "A1 批注预览" });
              await expect(preview.getByLabel("下一条批注")).toBeVisible();
              await record("单元格批注预览", preview);
              await preview.getByLabel("关闭批注预览").click();
              await page.locator("[data-cell='0:0']").click({ button: "right" });
              const cellMenu = page.getByRole("menu", { name: "单元格菜单" });
              await record("单元格右键菜单", cellMenu);
              await cellMenu.getByRole("menuitem", { name: "插入", exact: true }).click();
              await record("右键插入", cellMenu.getByRole("menu", { name: "插入" }));
              for (const label of ["插入单元格", "删除单元格"]) {
                await cellMenu.getByRole("menuitem", { name: label, exact: true }).click();
                await record("右键" + label, cellMenu.getByRole("menu", { name: label, exact: true }));
              }
              await page.keyboard.press("Escape");
              await expect(cellMenu).toBeHidden();
              await sharePanel();
              await toolbar.getByRole("button", { name: "表格保护" }).click();
              const panel = page.getByRole("complementary", { name: "表格保护" });
              await expect(panel.getByText("保存保护")).toBeVisible();
              await record("表格保护", panel);
              await page.keyboard.press("Escape");
              await expect(panel).toBeHidden();
              const header = page.locator('.ss-grid__colhead-cell[data-col="0"]');
              await header.hover();
              await record("列头", header);
              await header.getByRole("button", { name: "A 列操作" }).click();
              const columns = page.getByRole("menu", { name: "列操作" });
              await record("列操作", columns, ["隐私填写"]);
              await columns.getByRole("menuitem", { name: "隐私填写" }).click();
              const privacy = page.getByRole("dialog", { name: "隐私填写" });
              await expect(privacy.getByRole("button", { name: "开启隐私填写" })).toBeEnabled();
              await record("隐私填写", privacy);
              await privacy.getByText("取消").click();
              await expect(privacy).toBeHidden();
              await toolbar.getByRole("button", { name: "收集表", exact: true }).click();
              const form = page.getByRole("dialog", { name: "收集表", exact: true });
              await expect(form.getByRole("button", { name: "活动报名" })).toBeVisible();
              await form.getByText("常用题库").click();
              await record("收集表出题 · 常用题库", form.locator(".collect-bank"));
              await form.getByText("常用题库").click();
              await record("收集表出题", form, ["常用题库","出题","填写设置","预览","发布与统计","关闭收集表","活动报名","每日打卡","意见反馈","从表头生成",
                "＋ 添加题目","收集表标题","填写说明","题型","必填","删除题目","题目标题","保存草稿","发布收集表","添加封面","添加题目图片","添加题目链接","插入在线文档"]);
              await form.getByRole("button", { name: "填写设置" }).click();
              await record("收集表设置", form, ["填写人员名单","每个账号限填一次","截止时间","允许填写者提交后修改答卷","收到或修改答卷时通知我","提醒未填写人员","结束语","添加结束页图片","添加跳转链接"]);
              await form.getByRole("button", { name: "关闭收集表" }).click();
              await expect(form).toBeHidden();
            }
            const triggers = toolbar.locator("button[data-oo-overlay-trigger]:visible:enabled");
            for (const trigger of await triggers.all()) {
              const name = await trigger.getAttribute("aria-label") ?? await trigger.getAttribute("title");
              expect(name).toBeTruthy();
              await trigger.click();
              await expect(trigger).toHaveAttribute("aria-expanded", "true");
              const popupId = await trigger.getAttribute("aria-controls");
              expect(popupId).toBeTruthy();
              const popup = page.locator(`[id="${popupId}"]`);
              await record(`${label} · ${name}`, popup);
              await page.keyboard.press("Escape");
              await expect(popup).toBeHidden();
            }
            const region = label === "开始" ? toolbar : page.getByRole("group", { name: "表格快捷操作" });
            for (const name of ["撤销", "重做"]) {
              await expect(page.getByRole("button", { name, exact: true })).toHaveCount(1);
              await expect(region.getByRole("button", { name, exact: true })).toBeVisible();
            }
          }
          if (surface.kind === "document" && label === "开始") {
            await toolbar.getByRole("combobox", { name: "字体", exact: true }).click();
            const fonts = page.locator(".oo-font-picker");
            await expect(fonts).toBeVisible();
            await record("开始 · 字体", fonts);
            await page.keyboard.press("Escape");
            await expect(fonts).toBeHidden();
            await toolbar.getByRole("combobox", { name: "字号", exact: true }).click();
            const sizes = page.getByRole("listbox", { name: "字号", exact: true });
            await expect(sizes).toBeVisible();
            await record("开始 · 字号", sizes);
            await page.keyboard.press("Escape");
            await expect(sizes).toBeHidden();
            for (const [label, trigger] of [["底纹颜色", "底纹颜色更多选项"], ["字体颜色", "字体颜色更多选项"], ["文字高亮", "高亮文本更多选项"]]) {
              await menu(trigger, "开始 · " + label, '[role=menu][aria-label="' + label + '选择"]');
            }
            await menu("拼音指南", "开始 · 拼音指南", '[role=menu][aria-label="带圈字符与拼音"]');
            await menu("下划线更多选项", "开始 · 下划线样式", '[role=menu][aria-label="下划线样式"]');
            await menu("项目符号更多选项", "开始 · 项目符号库", '[role=menu][aria-label="项目符号库"]');
            await menu("数字编号更多选项", "开始 · 数字编号库", '[role=menu][aria-label="数字编号库"]');
            for (const [trigger, name, title] of [["项目符号更多选项","自定义项目符号","自定义符号列表"],["数字编号更多选项","自定义编号","自定义编号列表"]]) {
              await toolbar.getByRole("button",{name:trigger,exact:true}).click();
              await page.getByRole("menuitem",{name,exact:true}).click();
              const dialog=page.getByRole("dialog",{name:title});
              await dialog.getByRole("button",{name:"多级"}).click();
              await dialog.getByRole("button",{name:"第2级"}).click();
              await dialog.getByLabel("制表位添加位置").check();
              await record("开始 · "+title,dialog);
              await dialog.getByRole("button",{name:"取消"}).click();
              await expect(dialog).toBeHidden();
              await expect(toolbar.getByRole("button",{name:"上标下标",exact:true})).toBeEnabled();
            }
            await toolbar.getByRole("button",{name:"段落设置",exact:true}).click();
            const paragraph = page.getByRole("dialog",{name:"段落",exact:true});
            await paragraph.getByLabel("行距",{exact:true}).selectOption("exact");
            await record("开始 · 段落设置",paragraph);
            for(const title of ["换行和分页","中文版式"]){
              await paragraph.getByRole("tab",{name:title}).click();
              await record("开始 · "+title,paragraph.locator(".paragraph-settings__body"));
            }
            await paragraph.getByRole("button",{name:"制表位",exact:true}).click();
            const tabs = page.getByRole("dialog",{name:"制表位",exact:true});
            await tabs.getByLabel("制表位位置",{exact:true}).fill("0.5");
            await record("段落设置 · 制表位",tabs);
            await record("制表位 · 位置单位",tabs.getByLabel("制表位位置单位"));
            await record("制表位 · 默认单位",tabs.getByLabel("默认制表位单位"));
            await tabs.getByRole("button",{name:"添加",exact:true}).click();
            await tabs.getByRole("button",{name:"选择 0.5 字符"}).click();
            await record("制表位 · 编辑位置",tabs,["更新","选择 0.5 字符","移除 0.5 字符"]);
            await tabs.getByRole("button",{name:"取消",exact:true}).click();
            await expect(paragraph).toBeHidden();
            await toolbar.getByRole("button",{name:"字体设置",exact:true}).click();
            const fontDialog = page.getByRole("dialog",{name:"字体设置",exact:true});
            await record("开始 · 字体设置",fontDialog);
            await record("字体设置 · 字形",fontDialog.getByLabel("字形",{exact:true}));
            await fontDialog.getByRole("combobox",{name:"西文字体",exact:true}).click();
            const western = page.getByRole("group",{name:"西文字体设置",exact:true});
            await record("字体设置 · 西文字体",western);
            await western.getByRole("option",{name:"使用中文字体"}).click();
            await record("字体设置 · 预设字号",fontDialog.getByLabel("预设字号"));
            await record("字体设置 · 下划线线型",fontDialog.getByLabel("下划线线型"));
            await fontDialog.getByLabel("下划线线型").selectOption("doubleWavy");
            await fontDialog.getByRole("button",{name:"下划线颜色",exact:true}).click();
            const underlineColors = page.getByRole("menu",{name:"下划线颜色选择"});
            await palette("字体设置 · 下划线颜色",underlineColors);
            await underlineColors.getByRole("menuitemradio",{name:"自动"}).click();
            await fontDialog.getByRole("tab",{name:"高级"}).click();
            await record("字体设置 · 高级",fontDialog.locator(".font-settings__advanced"));
            for(const label of ["间距方式","间距单位"]){
              await record("字体设置 · "+label,fontDialog.getByLabel(label));
            }
            await fontDialog.getByRole("button",{name:"取消",exact:true}).click();
            await expect(fontDialog).toBeHidden();
            await menu("调整行距", "开始 · 行距", '[role=menu][aria-label="行距"]');
            await menu("更多样式", "开始 · 更多段落样式", '[role=menu][aria-label="更多段落样式"]');
            await page.getByRole("button", { name: "样式窗格", exact: true }).click();
            const pane = page.getByRole("complementary", { name: "样式窗格" });
            await record("开始 · 样式窗格", pane);
            await pane.getByRole("button", { name: "关闭", exact: true }).click();
            await expect(pane).toBeHidden();
            await menu("上标下标", "开始 · 上标下标", '[role=menu][aria-label="上标下标"]');
            for (const title of ["字符间距", "字符缩放"]) {
              await menu(title, "开始 · " + title, '[role=dialog][aria-label="' + title + '"]');
            }
            await menu("插入菜单", "快捷插入", '[aria-label="快捷插入菜单"]');
            for (const name of ["形状", "文本框", "控件", "内容块", "尾注脚注"]) {
              await toolbar.getByRole("button", { name: "插入菜单", exact: true }).click();
              const quick = page.getByRole("menu", { name: "快捷插入菜单" });
              await quick.getByRole("menuitem", { name, exact: true }).click();
              const area = "快捷插入 · " + name;
              const sub = page.getByRole("menu", { name: area, exact: true });
              await record(area, sub);
              if(name==="文本框") await recordArt(area,sub);
              await page.keyboard.press("Escape");
              await expect(sub).toBeHidden();
              if (await quick.isVisible()) await page.keyboard.press("Escape");
              await expect(quick).toBeHidden();
            }
            await menu("插件", "插件", '[role=menu][aria-label="插件"]');
            await menu("PDF转换", "PDF 转换", '[role=menu][aria-label="PDF转换"]');
          }
          if (surface.kind === "document" && label === "审阅") {
            await record("状态栏", page.locator(".editor__statusbar--document"), ["字数统计"]);
            await toolbar.getByRole("button", { name: "字数统计", exact: true }).click();
            const stats = page.getByRole("dialog", { name: "字数统计详情" });
            await record("状态栏 · 字数统计", stats);
            await page.keyboard.press("Escape");
            await expect(stats).toBeHidden();
            await toolbar.getByRole("button", { name: "查找", exact: true }).click();
            const find = page.getByRole("region", { name: "查找和替换" });
            await record("查找和替换", find);
            await find.getByRole("button", { name: "展开替换" }).click();
            await record("查找和替换", find, ["替换内容", "返回查找", "替换", "全部替换"]);
            await find.getByRole("button", { name: "关闭查找" }).click();
            await expect(find).toBeHidden();
            await menu("显示标记", "审阅 · 显示标记", '[role=menu][aria-label="显示标记"]');
            await menu("接受", "审阅 · 接受修订", '[role=menu][aria-label="接受修订"]');
            await menu("拒绝", "审阅 · 拒绝修订", '[role=menu][aria-label="拒绝修订"]');
            await menu("标记选项", "审阅 · 标记选项", '[role=menu][aria-label="标记选项"]');
            await toolbar.getByRole("button", { name: "标记选项", exact: true }).click();
            await page.getByRole("menuitem", { name: "并排对照", exact: true }).click();
            const preview = page.getByRole("dialog", { name: "修订预览" });
            await expect(preview).toContainText("暂无待处理的修订建议");
            await record("审阅 · 修订预览", preview);
            await preview.getByRole("button", { name: "关闭预览" }).click();
            await expect(preview).toBeHidden();
            const tracking = toolbar.getByRole("button", { name: "修订模式", exact: true });
            await tracking.click();
            const panel = page.getByRole("complementary", { name: "文档审阅" });
            await expect(panel.getByRole("button", { name: "提出建议" })).toBeDisabled();
            await page.locator(".block-row__content").first().click();
            const direct = page.getByRole("group", { name: "正文修订" });
            await expect(direct.getByRole("textbox")).toBeFocused();
            await page.keyboard.insertText("核对输入");
            const submit = direct.getByRole("button", { name: "提交修订" });
            await expect(submit).toBeEnabled();
            // Undo the replacement to capture the no-change guard without sending a suggestion.
            await direct.getByRole("textbox").fill("");
            await expect(submit).toBeDisabled();
            await record("审阅 · 正文修订", direct);
            await direct.getByRole("textbox").fill("取消这条修订");
            await direct.getByRole("button", { name: "取消修订" }).click();
            await expect(direct).toBeHidden();
            await record("审阅 · 行内标记", panel.getByRole("group", { name: "行内标记" }));
            await record("审阅 · 格式修订", panel.getByRole("group", {name: "格式修订"}));
            await record("审阅 · 批注与建议", panel, ["关闭","使用当前选区","评论内容","建议替换为","添加评论","提出建议"]);
            await tracking.click();
            await panel.getByLabel("评论内容").fill("修订卡片清单");
            await panel.getByLabel("建议替换为").fill("清单示例");
            await panel.getByRole("button", {name: "提出建议", exact:true}).click();
            const card = panel.locator("[data-review-thread-id]").filter({hasText:"修订卡片清单"});
            await expect(card.getByRole("button", {name:"接受",exact:true})).toBeEnabled();
            await record("审阅 · 修订卡片", card);
            await card.getByRole("button", {name:"拒绝",exact:true}).click();
            await expect(card).toContainText("已拒绝");
            await panel.getByRole("button", { name: "关闭", exact: true }).click();
            const protection = page.getByRole("dialog", { name: "限制编辑" });
            await page.getByRole("button", { name: "限制编辑", exact: true }).click();
            await record("审阅 · 限制编辑", protection);
            const password = "inventory-only";
            await protection.getByLabel("保护密码").fill(password);
            await protection.getByLabel("确认密码").fill(password);
            await protection.getByRole("button", { name: "启动保护" }).click();
            await expect(protection).toBeHidden();
            await toolbar.getByRole("button", { name: "查看保护", exact: true }).click();
            await record("审阅 · 解除保护", protection);
            await protection.getByLabel("保护密码").fill(password);
            await protection.getByRole("button", { name: "解除保护" }).click();
            await expect(protection).toBeHidden();
            await expect(page.locator(".block-row__content").first()).toBeEditable();
          }
          if (surface.kind === "document" && label === "插入") {
            await toolbar.getByRole("button", { name: "云文件", exact: true }).click();
            const cloud = page.getByRole("dialog", { name: "插入云文件" });
            await record("插入云文件", cloud, ["关闭云文件窗口", "工作区文件", "微云分享链接", "搜索云文件", "云文件范围", "刷新", "取消", "插入副本"]);
            await cloud.getByRole("button", { name: "微云分享链接", exact: true }).click();
            await record("插入云文件", cloud, ["微云链接", "链接显示文字", "插入链接"]);
            await page.keyboard.press("Escape");
            await expect(cloud).toBeHidden();
            await menu("在线文档", "插入在线文档", 'dialog[aria-label="插入在线文档"]');
            await menu("更多插入", "更多插入", '[aria-label="更多插入项"]');
            for (const label of ["思维导图", "流程图"]) {
              const area = "插入" + label;
              await toolbar.getByRole("button", { name: label, exact: true }).click();
              const dialog = page.getByRole("dialog", { name: area });
              await record(area, dialog);
              await dialog.getByRole("button", { name: "选择已有文件" }).click();
              await record(area, dialog, ["搜索图示", "插入"]);
              await page.keyboard.press("Escape");
              await expect(dialog).toBeHidden();
            }
            await menu("文本框", "插入文本框", '[aria-label="插入文本框"]');
            await toolbar.getByRole("button",{name:"文本框",exact:true}).click();
            const boxMenu=page.getByRole("menu",{name:"插入文本框",exact:true});
            await recordArt("插入文本框",boxMenu);
            if(await boxMenu.isVisible())await page.keyboard.press("Escape");
            await expect(boxMenu).toBeHidden();
            await menu("形状", "插入形状", '[aria-label="插入形状"]');
            await menu("公式", "插入公式", '[aria-label="插入公式"]');
            for (const [trigger, area] of [
              ["内容块模板", "内容块模板"], ["文档控件", "文档控件"], ["分隔线", "分隔线样式"],
              ["分隔符", "分隔符"], ["页码", "页码设置"], ["脚注", "脚注尾注"],
            ] as const) await menu(trigger, area, '[role="menu"][aria-label="' + area + '"]');
          }
        }
      } else {
        await record("主工具栏", toolbar);
      }
      if (surface.kind === "document") {
        await menu("文件菜单", "文件菜单", '[role=menu][aria-label="文件菜单"]');
        await page.getByRole("tab", { name: "审阅", exact: true }).click();
        await toolbar.getByRole("button", { name: "修订模式", exact: true }).click();
        await page.getByRole("button", { name: "工具栏切换" }).click();
        await page.getByRole("menuitem", { name: "简约工具栏" }).click();
        const exitReview = page.getByRole("button", { name: "退出修订模式", exact: true });
        await expect(exitReview).toBeVisible();
        await record("简约 · 修订模式", page.locator("header.editor__topbar"), ["退出修订模式"]);
        await exitReview.click();
        await expect(exitReview).toBeHidden();
        await expect(page.getByRole("group", { name: "格式修订" })).toBeHidden();
        await page.getByRole("complementary", { name: "文档审阅" }).getByRole("button", { name: "关闭", exact: true }).click();
        await page.locator(".block-row__content").first().click();
        await expect(page.locator(".editor__toolbar-bar").getByRole("button", { name: "加粗", exact: true })).toBeEnabled();
        checkedControl("文档", "简约 · 修订模式", "退出修订模式");
        const compact = page.locator(".editor__toolbar-bar");
        await record("简约", compact);
        for (const name of ["块样式", "字体", "字号", "行距"]) {
          await compact.getByRole("combobox", { name, exact: true }).click();
          const popup = name === "字体" ? page.locator(".oo-font-picker") : page.getByRole("listbox", { name, exact: true });
          await record("简约 · " + name, popup);
          await page.keyboard.press("Escape");
          await expect(popup).toBeHidden();
        }
        for (const name of ["底纹颜色", "字体颜色", "文字高亮"]) {
          await menu(name + "更多选项", "简约 · " + name, '[role=menu][aria-label="' + name + '选择"]');
        }
        await menu("菜单", "简约菜单", '[role=menu][aria-label="功能菜单"]');
        await menu("插入内容", "简约插入", '[role=menu][aria-label="插入内容"]');
      } else if (surface.kind === "spreadsheet") {
        await menu("文件", "文件菜单", ".ss__filemenu");
        await record("公式栏", page.locator(".ss__formula-bar"));
        await record("状态栏", page.locator(".ss__statusbar"));
        const root = "http://127.0.0.1:8788/api/artifacts";
        const source = await (await request.post(root,{data:{kind:"spreadsheet",title:"引用来源采集"}})).json();
        try {
          const field = page.getByRole("textbox",{name:"公式栏",exact:true});
          await field.fill("=IMPORTRANGE(");
          await record("跨文件引用",page.locator(".ss__formula-bar"),["选择源表格"]);
          await page.getByRole("button",{name:"选择源表格"}).click();
          const dialog = page.getByRole("dialog",{name:"跨文件引用"});
          await dialog.getByLabel("源表格",{exact:true}).selectOption(source.id);
          await expect(dialog.getByLabel("源工作表")).toBeEnabled();
          await record("跨文件引用",dialog);
          await dialog.getByRole("button",{name:"取消"}).click();
          await expect(field).toBeFocused();
          await field.press("Escape");
        } finally { await request.delete(root+"/"+source.id); }
      } else if (surface.kind === "presentation") {
        await menu("文件", "文件菜单", ".ppt-filemenu");
      } else if (surface.kind === "mindmap") {
        await menu("文件菜单", "文件菜单", ".mm-file-menu");
        await menu("插入", "插入", ".mm-drop-menu");
      } else {
        await menu("文件菜单", "文件菜单", ".wb-file-menu");
      }
      if (surface.kind === "whiteboard") {
        await record("视图与历史", page.locator(".wb-bottom-right"));
        await menu("白板评论列表", "评论列表", '[aria-label="白板评论"]');
        await page.getByRole("button", { name: "分区管理", exact: true }).click();
        await record("分区管理（空白）", page.getByRole("complementary", { name: "分区管理" }));
        await page.getByRole("button", { name: "关闭分区管理" }).click();
        await menu("分区 (F)", "分区尺寸", '[aria-label="分区尺寸预设"]');
        await page.getByRole("button", { name: "分区 (F)", exact: true }).click();
        await page.getByRole("menuitem", { name: "自定义尺寸…" }).click();
        const customFrame = page.getByRole("dialog", { name: "自定义分区" });
        await record("自定义分区", customFrame);
        await customFrame.getByRole("button", { name: "取消" }).click();
        await menu("便签 (N)", "便签颜色", '[aria-label="选择便签颜色"]');
        await menu("图形 (S)", "图形库", ".wb-popover-panel--shapes");
        await menu("连线 (L)", "连线类型", '[aria-label="连线类型"]');
        await menu("马克笔 (P)", "画笔设置", '[aria-label="画笔设置"]');
        await menu("贴纸与图标", "贴纸库", ".wb-popover-panel--stickers");
        await menu("更多工具", "更多工具", '[aria-label="白板更多工具"]');
        for (const kind of ["链接卡片", "在线文档"]) {
          await page.getByRole("button", { name: "更多工具", exact: true }).click();
          await page.getByRole("menuitem", { name: kind }).click();
          const panel = page.getByRole("dialog", { name: "插入" + kind });
          await record("插入" + kind, panel);
          await page.keyboard.press("Escape");
          await expect(panel).toBeHidden();
        }
        await menu("画布缩放比例", "缩放比例", '[aria-label="缩放比例预设"]');
      }
      const fileMenu = ["presentation", "spreadsheet"].includes(surface.kind) ? "文件" : "文件菜单";
      await page.getByRole("button", { name: fileMenu, exact: true }).click();
      await page.getByRole("menuitem", { name: "保存版本", exact: true }).click();
      const history = page.getByRole(surface.kind === "document" ? "complementary" : "dialog", { name: "历史版本" });
      await expect(history.getByRole("textbox", { name: "版本名称" })).toBeVisible();
      await record("历史版本 · 筛选", history.getByRole("group", { name: "筛选版本" }));
      await record("历史版本 · 命名", history.locator(".revision-actions"));
      await history.getByRole("button", { name: "取消", exact: true }).click();
      await record("历史版本 · 当前版", history.locator(".revision-actions"));
      if (surface.kind === "document") {
        await expect(history.getByRole("button", { name: "下载文本" })).toBeVisible();
        await record("历史版本 · 预览", history.locator(".history-panel__detail"));
      } else {
        await expect(history.getByRole("article")).toBeVisible();
        await record("历史版本 · 预览", history.locator(".revision-inline"));
      }
      expect(await readArtifactRevision(request, id)).toBe(revision);
      await history.getByRole("button", { name: "浏览记录" }).click();
      const visits = history.getByRole("region", { name: "浏览记录" });
      const viewButton = (name: string) => visits.getByRole("button", { name, exact: true });
      await expect(viewButton("开启记录")).toBeEnabled();
      await record("历史版本 · 浏览记录", visits);
      await viewButton("开启记录").click();
      await expect(viewButton("关闭记录")).toBeEnabled();
      for (let i = 0; i < 21; i++) {
        const report = await request.post("http://127.0.0.1:8788/api/artifacts/" + id + "/views", { data: { visitId: randomUUID() } });
        expect(report.status()).toBe(204);
      }
      await viewButton("刷新记录").click();
      await expect(viewButton("加载更多")).toBeVisible();
      await record("历史版本 · 浏览明细", visits, ["关闭记录", "清空记录", "加载更多"]);
      await viewButton("清空记录").click();
      await record("历史版本 · 清空浏览记录", visits.getByRole("group", { name: "清空浏览记录" }));
      await viewButton("取消").click();
      await viewButton("返回修订记录").click();
      await history.getByRole("button", { name: surface.kind === "document" ? "关闭" : "关闭历史版本", exact: true }).click();

      // Create one revision deliberately. Opening or cancelling restore must not add another.
      if (surface.kind === "document") {
        await page.getByRole("button", { name: "工具栏切换" }).click();
        await page.getByRole("menuitem", { name: "专业工具栏" }).click();
        await page.getByRole("tab", { name: "引用", exact: true }).click();
        await toolbar.getByRole("button", { name: "目录", exact: true }).click();
        await expect(page.getByRole("navigation", { name: "文档内嵌目录" })).toBeVisible();
        await toolbar.getByRole("button", { name: "设置目录", exact: true }).click();
        const settings = page.getByRole("dialog", { name: "设置目录" });
        await record("引用 · 设置目录", settings, ["应用"]);
        await settings.getByRole("button", { name: "关闭" }).click();
      } else if (surface.kind === "spreadsheet") {
        await page.locator("[data-cell='0:0']").dblclick();
        const cell = page.locator("input.ss-grid__editor");
        await cell.fill("版本对照");
        await cell.press("Enter");
      } else if (surface.kind === "mindmap") {
        await page.getByRole("button", { name: "中心主题", exact: true }).click();
        await page.getByRole("textbox", { name: "主题文字" }).press("Escape");
      } else if (surface.kind === "presentation") {
        await page.getByRole("tab", { name: "开始", exact: true }).click();
        await page.getByRole("button", { name: "创建首张幻灯片", exact: true }).click();
      } else {
        await page.getByRole("button", { name: "文本 (T)", exact: true }).click();
        await page.getByLabel("白板画布", { exact: true }).click();
        await page.getByRole("textbox", { name: "白板文字" }).blur();
      }
      await expect.poll(() => readArtifactRevision(request, id)).toBe(revision + 1);
      await page.getByRole("button", { name: fileMenu, exact: true }).click();
      await page.getByRole("menuitem", { name: "历史版本", exact: true }).click();
      await history.getByRole("button", { name: new RegExp("^版本 " + revision + " ") }).click();
      await expect(history.getByRole("button", { name: "恢复此版" })).toBeEnabled();
      await record("历史版本 · 旧版", history, ["恢复此版"]);
      await history.getByRole("button", { name: "恢复此版" }).click();
      await record("历史版本 · 确认恢复", history, ["取消", "确认恢复"]);
      await history.getByRole("button", { name: "取消", exact: true }).click();
      await expect(history.getByRole("button", { name: "确认恢复" })).toHaveCount(0);
      expect(await readArtifactRevision(request, id)).toBe(revision + 1);
      expect(errors).toEqual([]);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  }
  {
    const { insert, snapshot, remove } = await insertFixture(request, page, "mindmap");
    const record = recorder("思维导图");
    try {
      await reviewControls("思维导图");
      const before = await snapshot();
      await page.locator(".mindmap-node").click({ button: "right" });
      await record("主题右键", page.getByRole("menu", { name: "主题右键菜单" }));
      await page.keyboard.press("Escape");
      await page.getByLabel("脑图画布",{exact:true}).click({button:"right",position:{x:30,y:75}});
      await record("画布右键", page.getByRole("menu", {name:"画布右键菜单"}));
      await page.getByRole("menuitem", { name: "画布格式设置" }).click();
      await record("画布背景", page.getByRole("group", { name: "画布背景" }));
      await page.getByRole("button", { name: "关闭格式面板" }).click();
      await page.getByRole("button", {name:"结构",exact:true}).click();
      await record("结构",page.locator(".mm-layout-popover"));
      await page.keyboard.press("Escape");
      await page.getByRole("button", {name:"主题风格",exact:true}).click();
      await record("主题风格",page.locator(".mm-theme-popover"));
      await page.keyboard.press("Escape");
      for (const [entry, name] of [["图标 / 优先级标记", "主题标记"], ["备注说明", "主题备注"], ["超链接", "主题链接"], ["插入 LaTeX 公式", "插入公式"]] as const) {
        await insert(entry);
        const dialog = page.locator("dialog[open]");
        await record(name, dialog);
        if (entry.startsWith("图标")) {
          for (const category of ["任务进度", "旗帜与星标", "表情与提醒"]) {
            await dialog.getByText(category, { exact: true }).click();
            await record("标记 · " + category, dialog.locator(".mm-marker-grid"));
          }
        }
        await page.keyboard.press("Escape");
        await expect(dialog).toHaveCount(0);
      }
      expect(await snapshot()).toEqual(before);
    } finally { await remove(); }
  }
  {
    const { insert, snapshot, commit, remove } = await insertFixture(request, page, "presentation");
    const record = recorder("幻灯片");
    try {
      await commit(() => insert("空白页面"));
      await reviewControls("幻灯片");
      const before = await snapshot();
      for (const [entry, name] of [["模板页面", "版式模板菜单"], ["形状", "形状列表"], ["图表", "图表类型"], ["表格", "选择表格行列"]] as const) {
        await insert(entry);
        const menu = page.locator('[aria-label="' + name + '"]');
        await record("插入 · " + entry, menu);
        await page.keyboard.press("Escape");
        await expect(menu).toBeHidden();
      }
      for (const [entry, name] of [["链接", "网页链接"], ["在线文档", "插入在线文档"], ["页脚页码", "插入 · 页脚页码"]] as const) {
        await insert(entry);
        const panel = page.getByRole("dialog");
        await record(name, panel);
        await panel.getByText("取消", { exact: true }).click();
        await expect(panel).toHaveCount(0);
      }
      await insert("整套模板");
      const dialog = page.getByRole("dialog", { name: "免费演示模板库" });
      await record("整套模板", dialog);
      await dialog.getByRole("tab", { name: /单页版式/ }).click();
      await record("模板库单页", dialog.locator(".ppt-templates__grid"));
      await dialog.getByRole("button", { name: "关闭模板库" }).click();
      await page.getByRole("tab", { name: "美化", exact: true }).click();
      for (const [name, label] of [["统一字体", "统一全文字体"], ["幻灯片比例", "幻灯片比例"]] as const) {
        await page.getByRole("toolbar", {name:"美化工具栏"}).getByRole("button", { name, exact: true }).click();
        const menu = page.locator('.pptr__menu[aria-label="' + label + '"]');
        await record("美化 · " + name, menu);
        await page.keyboard.press("Escape");
        await expect(menu).toBeHidden();
      }
      await page.getByRole("tab", { name: "切换", exact: true }).click();
      await page.getByRole("combobox", { name: "切换时长", exact: true }).click();
      const durations = page.getByRole("listbox", { name: "切换时长", exact: true });
      await record("切换 · 时长", durations);
      await page.keyboard.press("Escape");
      await expect(durations).toBeHidden();
      expect(await snapshot()).toEqual(before);
      await page.getByRole("tab", { name: "开始", exact: true }).click();
      const home = page.getByRole("toolbar", { name: "开始工具栏" });
      const click = (name: string) => home.getByRole("button", { name, exact: true }).click();
      await record("开始 · 幻灯片操作", home.locator(".pptr__slide-actions"));
      await record("开始 · 页面工具", home, ["插入", "文本框", "形状", "播放演示"]);
      await click("插入");
      await record("开始 · 插入", page.locator('[aria-label="插入菜单"]'));
      await page.keyboard.press("Escape");
      for (const [target, menus] of [["文本框", ["字号", "文字颜色"]], ["形状", ["填充颜色", "边框颜色", "排列"]]] as const) {
        await commit(() => click(target));
        const initial = await snapshot();
        if (target === "文本框") {
          await page.locator(".presentation-studio__node").filter({ hasText: "双击输入文本" }).dblclick();
          const editor = page.getByLabel("编辑文本对象");
          await editor.press("ControlOrMeta+a");
          const range = page.getByRole("toolbar", { name: "所选文字格式" });
          const edit = range.getByRole("button", { name: "设置所选文字链接" });
          await expect(edit).toBeEnabled();
          await record("文字链接", range, ["设置所选文字链接"]);
          await edit.click();
          const dialog = page.getByRole("dialog", { name: "文字链接" });
          await dialog.getByLabel("链接地址").fill("https://example.org/");
          await dialog.getByText("应用", { exact: true }).click();
          await expect(edit).toHaveAttribute("aria-pressed", "true");
          await edit.click();
          await record("文字链接", dialog);
          await dialog.getByText("取消", { exact: true }).click();
          await editor.press("Escape");
          await expect(editor).toBeHidden();
          expect(await snapshot()).toEqual(initial);
        }
        for (const name of menus) {
          await click(name);
          const list = name === "排列" ? page.getByRole("group", { name: "排列菜单" })
            : page.getByRole("listbox", { name: name === "字号" ? "字号列表" : name });
          await record("开始 · " + name, list);
          await page.keyboard.press("Escape");
          await expect(list).toBeHidden();
        }
        expect(await snapshot()).toEqual(initial);
      }
      await commit(async () => {
        await insert("图表");
        await page.getByRole("menuitem", { name: "折线图", exact: true }).click();
      });
      const chart = page.getByRole("toolbar", { name: "图表工具栏" });
      await record("图表数据", chart, ["编辑图表"]);
      const current = await snapshot();
      await chart.getByRole("button", { name: "编辑图表" }).click();
      await record("图表数据", page.locator("section.presentation-studio__inspector-section").filter({ has: page.getByRole("heading", { name: "图表数据" }) }));
      expect(await snapshot()).toEqual(current);
      await page.getByRole("button",{ name:"关闭对象检查器" }).click();
      await commit(async () => {
        const chooser = page.waitForEvent("filechooser");
        await insert("图片");
        await (await chooser).setFiles({name:"裁剪.png", mimeType:"image/png", buffer:mediaPng});
      });
      const picture = page.getByRole("toolbar", { name: "图片工具栏" });
      await expect(picture.getByRole("link", { name: "下载原始图片" })).toBeVisible();
      await record("图片操作栏", picture, ["图片设置","下载原始图片"]);
      const original = await snapshot();
      await picture.getByRole("button", { name:"图片设置", exact:true }).click();
      const settings = page.getByRole("region",{ name:"图片设置", exact:true });
      await expect(settings.getByRole("link", { name: "下载原始图片" })).toBeVisible();
      await record("图片设置", settings);
      await settings.getByLabel("左侧裁剪百分比").fill("15");
      expect(await snapshot()).toEqual(original);
      await commit(() => settings.getByRole("button",{ name:"应用图片设置" }).click());
      await expect(settings.getByRole("button", { name:"恢复原图" })).toBeEnabled();
      await record("图片设置", settings, ["恢复原图"]);
    } finally { await remove(); }
  }
  // Use the same sales dataset as the calculation tests. Only the independent
  // fixture is changed to capture the edit state and chart configuration.
  {
    const { remove, snapshot } = await pivotFixture(request, page, 83);
    const record = recorder("表格");
    try {
      const charts = page.getByRole("complementary", { name: "图表面板" });
      await page.locator(".ss__header").getByRole("button", { name: "图表", exact: true }).click();
      await expect(charts.getByRole("img")).toBeVisible();
      await expect.poll(async () => (await snapshot()).revision).toBe(3);
      await record("图表面板", charts);
      await charts.getByText("删除图表").click();
      await expect(charts.getByText("生成柱状图")).toBeEnabled();
      await record("空图表面板", charts);
      await expect.poll(async () => (await snapshot()).revision).toBe(4);
      await charts.getByLabel("关闭图表面板").click();
      await page.getByRole("tab", { name: "插入", exact: true }).click();
      await page.getByRole("toolbar", { name: "插入" }).getByRole("button", { name: "免费模板" }).click();
      const gallery = page.getByRole("dialog", { name: "免费表格模板" });
      await record("免费模板库", gallery);
      await gallery.getByLabel("关闭模板库").click();
      const pivotButton = page.getByRole("toolbar", { name: "插入" }).getByRole("button", { name: "透视表", exact: true });
      await pivotButton.click();
      const dialog = page.getByRole("dialog", { name: "数据透视表" });
      await dialog.getByLabel("筛选字段").selectOption("2");
      await dialog.getByText("自定义字段名称").click();
      await dialog.getByLabel("插入位置").selectOption("current");
      await expect(dialog.getByText("生成到当前表")).toBeEnabled();
      await record("创建透视表", dialog);
      await dialog.getByLabel("数据范围", { exact: true }).fill("A1:D95");
      await expect(dialog.getByText("88 条记录", { exact: false })).toBeVisible();
      await dialog.getByRole("button", { name: "多选筛选值" }).click();
      const filter = page.getByRole("dialog", { name: "多选筛选值" });
      await expect(filter.getByText("已选 85 项")).toBeVisible();
      await record("透视表多选筛选", filter, ["搜索筛选值", "勾选搜索结果", "清空勾选", "勾选筛选项", "上一页", "下一页", "取消多选", "应用筛选"]);
      await filter.getByText("取消多选").click();
      await dialog.getByLabel("数据范围", { exact: true }).fill("A1:D5");
      await expect(dialog.getByText("4 条记录", { exact: false })).toBeVisible();
      for (const name of ["行分组", "列分组", "汇总指标"]) {
        await dialog.getByRole("button", { name: "添加" + name, exact: true }).click();
        const level = dialog.getByRole("group", { name: name + " 2", exact: true });
        await record("透视表多字段", level);
        if (name !== "汇总指标") await record("透视表多字段", dialog, [name === "行分组" ? "显示行小计" : "显示列小计"]);
        await level.getByRole("button", { name: "移除" + name + " 2" }).click();
        await expect(level).toHaveCount(0);
      }
      await dialog.getByLabel("选择数据范围").click();
      await record("选取透视表区域", dialog.locator("footer"));
      await dialog.getByText("返回设置").click();
      await dialog.getByLabel("插入位置").selectOption("new");
      // Changing the destination schedules an asynchronous pivot preview.
      const generate = dialog.getByRole("button", { name: "生成到新工作表" });
      await expect(generate).toBeEnabled();
      await record("新表透视表", dialog.locator("footer"));
      await generate.click();
      await expect.poll(async () => (await snapshot()).revision).toBe(5);
      await expect(page.locator(".ss__sheet-tab.is-active")).toContainText("数据透视表");
      // The server can expose revision 5 before the client clears its saving flag.
      const pivotTools = page.locator(".ss__pivot-tools");
      await expect(pivotTools.getByRole("button", { name: "编辑透视表", exact: true })).toBeEnabled();
      await record("透视表公式栏", pivotTools);
      const pivotCorner = page.locator('[data-cell="0:0"]');
      await expect(pivotCorner.getByRole("button", { name: "筛选透视表" })).toBeEnabled();
      await record("透视表结果区", pivotCorner, ["筛选透视表"]);
      await page.locator('[data-cell="1:1"]').click({ button: "right" });
      const refresh = page.getByRole("menuitem", { name: "编辑或刷新透视表" });
      await record("透视表右键", page.getByRole("menu", { name: "单元格菜单" }));
      await refresh.click();
      await expect(dialog.getByText("刷新并应用")).toBeEnabled();
      await record("编辑透视表", dialog);
      await dialog.getByText("取消").click();
      await expect(dialog).toHaveCount(0);
      expect((await snapshot()).revision).toBe(5);
      await page.locator(".ss__sheet-tab").first().click({ button: "right" });
      // The smart-table action is sampled with the smart-table fixture.
      await record("工作表操作", page.getByRole("menu", { name: "工作表操作" }),
        ["重命名工作表", "复制工作表", "导出本表 CSV", "删除工作表"]);
      await page.locator(".ss__ctxmenu-overlay").click({position:{x:5,y:5}});
      expect((await snapshot()).revision).toBe(5);
      expect(errors).toEqual([]);
    } finally { await remove(); }
  }
  {
    await page.goto("/");
    await page.getByRole("button", { name: /^(账号菜单，|工作区设置$)/ }).filter({ visible: true }).first().click();
    await recorder("工作台")("工作区设置 · 导入", page.getByRole("dialog", { name: "工作区设置" }), ["导入策略"]);
    await page.getByLabel("导入策略").click();
    await page.getByRole("option", { name: "兼容导入并报告降级" }).click();
    await page.keyboard.press("Escape");
    const uploaded = page.waitForResponse(r => r.url().endsWith("/api/artifacts/import") && r.request().method() === "POST");
    const [picker] = await Promise.all([page.waitForEvent("filechooser"), page.locator(".head-actions").getByText("导入文件").click()]);
    await picker.setFiles({
      name: "链接样表.xlsx", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      buffer: await readFile(new URL("../../../../fixtures/spreadsheet/link_tips.xlsx", import.meta.url)),
    });
    const { id } = await (await uploaded).json();
    const record = recorder("表格");
    try {
      const report = page.getByRole("complementary", { name: "Excel 导入报告" });
      await record("导入报告", report);
      await report.getByText("关闭报告").click();
      await record("导入报告 · 已收起", page.locator(".ss-import-entry"));
      await page.getByRole("tab", { name: "公式" }).click();
      await page.getByRole("toolbar", { name: "公式" }).getByRole("button", { name: "计算选项" }).click();
      await page.getByRole("menuitem", { name: "手动计算", exact: true }).click();
      await expect(page.locator(".ss__status")).toHaveText("已同步 · revision 2");
      await record("状态栏 · 手动计算", page.locator(".ss__statusbar"), ["手动计算 · 立即计算 (F9)"]);
    } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
  }
  // Capture link states in an independent workbook. Selecting a file never grants access.
  {
    const response = await request.post("http://127.0.0.1:8788/api/artifacts", {
      data: { kind: "spreadsheet", title: "E2E spreadsheet links" },
    });
    const { id } = await response.json();
    const record = recorder("表格");
    try {
      await page.goto(`/?doc=${id}`);
      const cell = page.locator('[data-cell="0:0"]');
      await cell.click();
      await page.getByRole("tab", { name: "插入" }).click();
      const bar = page.getByRole("toolbar", { name: "插入" });
      const dialog = page.getByRole("dialog");
      await bar.getByRole("button", { name: "在线文档", exact: true }).click();
      await record("插入在线文档", dialog);
      await dialog.getByText("取消").click();
      await bar.getByRole("button", { name: "链接", exact: true }).click();
      await record("插入链接", dialog);
      await dialog.getByText("单元格 / 工作表").click();
      await record("插入表内链接", dialog);
      await dialog.getByText("网页", { exact: true }).click();
      await dialog.getByLabel("链接地址").fill("https://example.org/guide");
      await dialog.getByLabel("显示文字").fill("查看指南");
      await dialog.getByRole("button", { name: "插入", exact: true }).click();
      await expect(cell.getByRole("link")).toBeVisible();
      await record("已链接单元格", cell);
      await cell.click({ button: "right" });
      await page.getByRole("menuitem", { name: "插入", exact: true }).click();
      const submenu = page.getByRole("menu", { name: "插入", exact: true });
      await record("右键插入（已链接）", submenu);
      await submenu.getByText("编辑链接").click();
      await record("编辑链接", dialog);
      await dialog.getByText("单元格 / 工作表").click();
      await record("编辑表内链接", dialog);
      await dialog.getByLabel("单元格或区域").fill("B2");
      await dialog.getByText("保存", { exact: true }).click();
      await expect(dialog).toBeHidden();
      await expect(cell.getByRole("button", { name: "跳转表内链接 A1" })).toBeVisible();
      await record("表内链接单元格", cell);
      await expect.poll(() => readArtifactRevision(request, id)).toBe(3);
      for (const image of [true, false]) {
        await page.locator(image ? '[data-cell="1:0"]' : '[data-cell="2:0"]').click();
        const chooser = page.waitForEvent("filechooser");
        if (image) {
          await bar.getByRole("button", { name: "图片", exact: true }).click();
          await page.getByRole("menuitem", { name: "单元格图片" }).click();
        } else await bar.getByRole("button", { name: "本地文件" }).click();
        await (await chooser).setFiles(image ? { name: "表格.png", mimeType: "image/png", buffer: mediaPng }
          : { name: "附件.txt", mimeType: "text/plain", buffer: Buffer.from("media") });
        const trigger = page.getByRole("button", { name: image ? "查看单元格图片 A2" : "查看附件 A3" });
        await trigger.click({ button: "right" });
        const menu = page.getByRole("menu", { name: image ? "单元格图片操作" : "本地文件操作" });
        await record(image ? "单元格图片右键" : "附件右键", menu);
        await menu.getByRole("menuitem", { name: image ? "预览图片" : "附件详情" }).click();
        await record(image ? "图片预览" : "附件详情", dialog);
        await page.keyboard.press("Escape");
        await expect(dialog).toBeHidden();
        await expect.poll(() => readArtifactRevision(request, id)).toBe(image ? 4 : 5);
      }
      const b1 = page.locator('[data-cell="0:1"]');
      const c1 = page.locator('[data-cell="0:2"]');
      await b1.dblclick();
      const editor = page.locator("input.ss-grid__editor");
      await editor.fill("批量链接");
      await editor.press("Enter");
      await expect.poll(() => readArtifactRevision(request, id)).toBe(6);
      await b1.click();
      await c1.click({ modifiers: ["Shift"] });
      await bar.getByRole("button", { name: "链接", exact: true }).click();
      await expect(dialog).toContainText("B1:C1");
      await record("批量插入链接", dialog);
      await dialog.getByText("单元格 / 工作表").click();
      await record("批量插入表内链接", dialog);
      await dialog.getByText("取消").click();
      await cell.click();
      await c1.click({ modifiers: ["Shift"] });
      await bar.getByRole("button", { name: "链接", exact: true }).click();
      await expect(dialog).toContainText("A1:C1");
      await record("批量编辑链接", dialog);
      await dialog.getByText("单元格 / 工作表").click();
      await record("批量编辑表内链接", dialog);
      await dialog.getByText("取消").click();
      await bar.getByRole("button", { name: "在线文档", exact: true }).click();
      await record("批量插入在线文档", dialog);
      await dialog.getByText("取消").click();
      expect(await readArtifactRevision(request, id)).toBe(6);
      await page.getByRole("button", { name: "查看单元格图片 A2" }).click({ button: "right" });
      await page.getByRole("menuitem", { name: "复制图片" }).click();
      await expect.poll(() => readArtifactRevision(request, id)).toBe(7);
      await page.getByRole("button", { name: "浮动图片 B3" }).press("Shift+F10");
      await record("浮动图片右键", page.getByRole("menu", { name: "浮动图片操作" }));
      await page.keyboard.press("Escape");
      expect(await readArtifactRevision(request, id)).toBe(7);
      expect(errors).toEqual([]);
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  }
  {
    const doc=await outlineFixture(request);
    const record=recorder("文档");
    try {
      await openDocument(page,doc.file.artifactId);
      const side=page.getByRole("complementary",{name:"文档目录"});
      const before=await doc.read();
      await selectDocumentText(page.locator(".block-row__content").first(),0,2);
      const floating = page.getByRole("toolbar", {name:"划词快捷工具栏"});
      await record("划词快捷工具栏", floating);
      await floating.getByRole("button",{name:"下划线更多选项"}).click();
      const underline = page.getByRole("menu",{name:"下划线样式"});
      await record("划词快捷工具栏 · 下划线样式", underline);
      await page.keyboard.press("Escape");
      await expect(underline).toBeHidden();
      await selectDocumentText(page.locator(".block-row__content").first(),0,2);
      await page.locator(".doc-ribbon__card").getByRole("button",{name:"拼音指南",exact:true}).click();
      await page.getByRole("menuitem",{name:"拼音指南"}).click();
      const guide=page.getByRole("dialog",{name:"拼音指南"});
      await record("拼音指南 · 上方注音",guide,["声调","关闭","逐字读音","重新识别","移除全部注音","取消","应用"]);
      await record("拼音指南 · 声调",guide.getByRole("combobox",{name:"声调"}));
      await guide.getByRole("button",{name:"取消"}).click();
      await record("大纲侧栏",side);
      await side.getByRole("button",{name:"智能大纲"}).click();
      const panel=side.getByRole("region",{name:"大纲建议"});
      await expect(panel.locator("select")).toHaveCount(6);
      await record("智能大纲",panel,["取消","应用大纲","第 1 项大纲级别"]);
      await panel.getByRole("button",{name:"取消"}).click();
      expect(await doc.read()).toEqual(before);
      await side.getByRole("button",{name:"智能大纲"}).click();
      await panel.getByRole("button",{name:"应用大纲"}).click();
      await expect.poll(()=>readArtifactRevision(request,doc.file.artifactId)).toBe(before.revision+1);
      const fold=side.getByRole("button",{name:"收起 第一章 走访安排"});
      await expect(fold).toBeVisible();
      await record("大纲侧栏",side,["收起 第一章 走访安排","第一章 走访安排"]);
      await fold.click();
      await record("大纲侧栏",side,["展开 第一章 走访安排"]);
      expect(await readArtifactRevision(request,doc.file.artifactId)).toBe(before.revision+1);
    }finally{await doc.remove()}
  }
  {
    const doc=await createDocumentFixture(request,"注音分组");
    const record=recorder("文档");
    try {
      await openDocument(page,doc.artifactId);
      const body=page.locator(".block-row__content").first();
      const text="重庆银行".repeat(16);
      await body.click();
      await page.keyboard.insertText(text);
      await expect(body).toHaveText(text);
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      const before=await readArtifactRevision(request,doc.artifactId);
      const characterMenu=async(name:string)=>{
        await page.locator(".doc-ribbon__card").getByRole("button",{name:"拼音指南",exact:true}).click();
        await page.getByRole("menuitem",{name,exact:true}).click();
      };
      await selectDocumentText(body,0,0);
      await characterMenu("带圈字符");
      const enclosed=page.getByRole("dialog",{name:"带圈字符",exact:true});
      await record("拼音指南 · 带圈字符",enclosed);
      await enclosed.getByRole("button",{name:"取消"}).click();
      await expect(enclosed).toBeHidden();
      await selectDocumentText(body,0,0);
      await characterMenu("拼音指南");
      const prompt=page.getByRole("alertdialog",{name:"拼音指南"});
      await record("拼音指南 · 空选区",prompt);
      await prompt.getByRole("button",{name:"确定"}).click();
      await expect(prompt).toBeHidden();
      await selectDocumentText(body,0,text.length);
      await characterMenu("拼音指南");
      const guide=page.getByRole("dialog",{name:"拼音指南"});
      await guide.getByRole("button",{name:"下一组"}).click();
      await record("拼音指南 · 上方注音",guide,["上一组","下一组"]);
      await guide.getByRole("button",{name:"取消"}).click();
      expect(await readArtifactRevision(request,doc.artifactId)).toBe(before);
    }finally{await deleteFixture(request,doc);}
  }
  {
    const doc=await createDocumentFixture(request,"E2E document ruler");
    const record=recorder("文档");
    try {
      await openDocument(page,doc.artifactId);
      const ribbon=page.locator(".doc-ribbon__card");
      const change=(name:string)=>page.getByRole("tab",{name,exact:true}).click();
      const action=(name:string)=>ribbon.getByRole("button",{name,exact:true}).click();
      const before=await readArtifactRevision(request,doc.artifactId);
      await page.locator(".block-row__content").first().click();
      await change("视图");
      await action("分页视图");
      await change("页面");
      const ruler=page.getByRole("region",{name:"文档标尺"});
      if(!await ruler.isVisible())await action("标尺");
      await expect(ruler.locator(".ruler-y__sheet")).toHaveCount(1);
      await record("页面 · 标尺",ruler);
      await ruler.getByRole("button",{name:"制表位类型"}).click();
      await record("标尺 · 制表位类型",ruler.getByRole("menu"));
      await page.keyboard.press("Escape");
      await action("标尺");
      await change("视图");
      await action("连页视图");
      expect(await readArtifactRevision(request,doc.artifactId)).toBe(before);
    } finally {await deleteFixture(request,doc)}
  }
  // Exercise selection-only controls in separate files. The insert itself
  // writes a revision, opening the contextual tools must leave it intact.
  {
    const shapeDoc = await createDocumentFixture(request, "E2E shape selection");
    try {
      await openDocument(page, shapeDoc.artifactId);
      await page.locator(".block-row__content").first().click();
      await page.getByRole("tab", { name: "插入", exact: true }).click();
      await page.getByRole("button", { name: "形状", exact: true }).click();
      await page.getByRole("menuitem", { name: "心形", exact: true }).click();
      await expect.poll(() => readArtifactRevision(request, shapeDoc.artifactId)).toBe(shapeDoc.revision + 1);
      const shape = page.getByRole("group", { name: "形状图形块" });
      await shape.getByRole("img").click();
      await expect(shape.getByRole("group", { name: "形状格式" })).toBeVisible();
      await recorder("文档")("形状格式", shape);
      expect(await readArtifactRevision(request, shapeDoc.artifactId)).toBe(shapeDoc.revision + 1);
    } finally {
      await deleteFixture(request, shapeDoc);
    }
  }
  {
    const boxDoc = await createDocumentFixture(request, "E2E text box");
    try {
      await openDocument(page,boxDoc.artifactId);
      await page.locator(".block-row__content").first().click();
      await page.getByRole("tab",{name:"插入",exact:true}).click();
      await page.getByRole("button",{name:"文本框",exact:true}).click();
      await page.getByRole("menuitem",{name:"横排文本框",exact:true}).click();
      const box=page.getByRole("group",{name:"文本框块"});
      await box.getByLabel("文本框内容").click();
      await expect(box.getByRole("group",{name:"文本框格式"})).toBeVisible();
      await recorder("文档")("文本框格式",box);
      await recordArt("文本框格式",box);
      await expect.poll(()=>readArtifactRevision(request,boxDoc.artifactId)).toBe(boxDoc.revision+1);
    } finally { await deleteFixture(request,boxDoc); }
  }
  for (const kind of ["table", "image"] as const) {
    const fixture = await createDocumentFixture(request, "E2E selection tools");
    const id = fixture.artifactId;
    const record = recorder("文档");
    try {
      await openDocument(page, id);
      if (kind === "table") {
        await page.locator(".block-row__content").first().click({ button: "right" });
        await record("空段落右键", page.getByRole("menu", { name: "文档右键菜单" }));
        await page.keyboard.press("Escape");
      }
      expect(await readArtifactRevision(request, id)).toBe(fixture.revision);
      await page.getByRole("button", { name: "插入块", exact: true }).click();
      const popup = page.getByRole("menu", { name: "块菜单" });
      if (kind === "table") {
        await record("插入块菜单", popup);
        await page.getByLabel("插入表格").click();
        await page.getByRole("gridcell", { name: "2行2列表格" }).click();
        const cells = page.getByRole("table", { name: "表格块" }).locator("td");
        await cells.first().click();
        await cells.nth(1).click({ modifiers: ["Shift"] });
        await expect(page.getByRole("button", { name: "合并单元格" })).toBeVisible();
        const floating = page.locator(".block-table__selection-toolbar");
        const captureBorders = async (name: string, menu: Locator) => {
          await record(name, menu);
          await menu.getByRole("menuitem", { name: "边框设置", exact: true }).click();
          await expect(menu.getByLabel("边框颜色")).toBeVisible();
          await record(name + "设置", menu);
          await menu.getByRole("menuitem", { name: "返回", exact: true }).click();
          await expect(menu.getByRole("menuitem", { name: "外部框线" })).toBeVisible();
        };
        await record("两格选区浮栏", floating);
        for (const label of ["水平对齐方式", "垂直对齐方式", "边框和框线"]) {
          await expect(floating).toBeVisible();
          await floating.getByRole("button", { name: label, exact: true }).click();
          const menu = page.getByRole("menu", { name: label, exact: true });
          if (label === "边框和框线") await captureBorders("两格选区浮栏 · 边框", menu);
          else await record("两格选区浮栏 · " + label, menu);
          await page.keyboard.press("Escape");
          await expect(menu).toBeHidden();
        }
        for (const axis of ["行", "列"]) {
          const selector = page.getByRole("button", { name: "选择第 1 " + axis, exact: true });
          await selector.click();
          await selector.click({ button: "right" });
          const menu = page.getByRole("menu", { name: axis + "操作菜单", exact: true });
          const name = "表格" + axis + "右键";
          await record(name, menu);
          for (const label of ["插入行列", "删除行列", "单元格对齐方式", "边框"]) {
            await menu.getByRole("menuitem", { name: label, exact: true }).click();
            const nested = page.getByRole("menu", { name: label, exact: true });
            if (label === "边框") await captureBorders(name + " · 边框", nested);
            else await record(name + " · " + label, nested);
            await page.keyboard.press("Escape");
            await expect(nested).toBeHidden();
            await expect(menu).toBeVisible();
          }
          await page.keyboard.press("Escape");
          await expect(menu).toBeHidden();
        }
      } else {
        await popup.getByRole("menuitem", { name: "图片", exact: true }).click();
        await popup.getByLabel("在此处上传图片", { exact: true }).setInputFiles({
          name: "inventory.svg", mimeType: "image/svg+xml",
          buffer: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><rect width="120" height="60" fill="blue"/></svg>'),
        });
        await page.locator(".block-image").click();
        const imageBar = page.getByRole("toolbar", { name: "图片工具栏" });
        await record("图片选中浮栏", imageBar);
        await record("图片选中浮栏 · 尺寸手柄", page.getByLabel("调整图片尺寸", { exact: true }));
        for (const trigger of ["翻转图片", "图片题注", "图片替代文本", "裁剪图片"]) {
          const name = trigger === "裁剪图片" ? "裁剪控制栏" : trigger;
          await imageBar.getByRole("button", { name: trigger, exact: true }).click();
          const panel = page.getByRole("dialog", { name, exact: true });
          await expect(panel).toBeVisible();
          await record("图片选中浮栏 · " + name, panel);
          if (trigger === "裁剪图片") {
            await record("图片选中浮栏 · 裁剪手柄", page.getByLabel("图片裁剪区域"));
          }
          await page.keyboard.press("Escape");
          await expect(panel).toBeHidden();
        }
      }
      await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
      expect(await readArtifactRevision(request, id)).toBe(fixture.revision + 1);
      expect(errors).toEqual([]);
    } finally {
      await deleteFixture(request, fixture);
    }
  }
  const board = await request.post("http://127.0.0.1:8788/api/artifacts", {
    data: { kind: "whiteboard", title: "E2E 白板属性工具栏" },
  });
  expect(board.ok()).toBeTruthy();
  const { id, version } = await board.json();
  try {
    await page.goto(`/?doc=${id}`);
    const record = recorder("白板");
    const area = page.getByLabel("白板画布", { exact: true });
    const props = page.getByRole("toolbar", { name: "对象属性浮窗" });
    let revision = version;
    const captureObject = async (label: string) => {
      revision++;
      await expect.poll(() => readArtifactRevision(request, id)).toBe(revision);
      await expect(props.getByRole("button", { name: "删除", exact: true })).toBeEnabled();
      await record(label + "属性", props);
    };
    await expect(area).toBeVisible();
    for (const [key, label, editor, x] of [
      ["t", "文本", "白板文字", 300], ["n", "便签", "便签文字", 650], ["r", "图形", "图形文字", 960],
    ] as const) {
      await page.keyboard.press(key);
      await area.click({ position: { x, y: 290 } });
      await page.getByRole("textbox", { name: editor }).blur();
      await captureObject(label);
    }
    for (const [title, panel] of [
      ["切换图形", '[aria-label="切换图形类型"]'], ["填充颜色", '[role=listbox][aria-label="填充颜色"]'],
      ["边框/线条样式", ".wb-stroke-popover"], ["文字颜色", '[role=listbox][aria-label="文字颜色"]'],
      ["图层与更多操作", '[aria-label="更多对象操作"]'],
    ] as const) {
      await props.getByTitle(title, { exact: true }).click();
      await record("图形 · " + title, page.locator(panel));
      await page.keyboard.press("Escape");
      await expect(page.locator(panel)).toBeHidden();
    }
    await area.locator(".wb-shape-box").click({ button: "right" });
    await record("图形右键", page.getByRole("menu", { name: "画布右键菜单" }));
    await page.keyboard.press("Escape");
    await page.keyboard.press("ControlOrMeta+a");
    await record("三对象多选", page.getByRole("toolbar", { name: "多选属性工具栏" }));
    expect(await readArtifactRevision(request, id)).toBe(revision);
    const box = (await area.boundingBox())!;
    await page.keyboard.press("l");
    await page.mouse.move(box.x + 350, box.y + 560);
    await page.mouse.down();
    await page.mouse.move(box.x + 750, box.y + 650, { steps: 6 });
    await page.mouse.up();
    await captureObject("连线");
    await page.getByRole("button", { name: "贴纸与图标", exact: true }).click();
    await page.getByRole("button", { name: "🎯", exact: true }).click();
    await captureObject("贴纸");
    await page.locator('input[type=file][accept*="image"]').setInputFiles({
      name: "inventory.svg", mimeType: "image/svg+xml",
      buffer: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="60"><rect width="120" height="60" fill="blue"/></svg>'),
    });
    await captureObject("图片");
    await page.keyboard.press("f");
    await area.click({ position: { x: 950, y: 600 } });
    await captureObject("分区");
    for (const [title, panel] of [
      ["填充颜色", '[role=listbox][aria-label="填充颜色"]'], ["边框/线条样式", ".wb-stroke-popover"],
    ] as const) {
      await props.getByTitle(title, { exact: true }).click();
      await record("分区 · " + title, page.locator(panel));
      await page.keyboard.press("Escape");
      await expect(page.locator(panel)).toBeHidden();
    }
    await page.getByRole("button", { name: "分区管理", exact: true }).click();
    await record("分区管理（单分区）", page.getByRole("complementary", { name: "分区管理" }));
    await page.getByRole("button", { name: "关闭分区管理" }).click();
    await page.getByTitle("从本分区演示").click();
    await record("演示控制栏（单分区）", page.getByRole("region", { name: "分区演示控制栏" }));
    await page.keyboard.press("Escape");
    await page.locator(".wb-frame__label").click({ button: "right" });
    await record("分区右键", page.getByRole("menu", { name: "画布右键菜单" }));
    await page.keyboard.press("Escape");
    await page.getByRole("button", { name: "脑图", exact: true }).click();
    await area.click({ position: { x: 300, y: 720 } });
    await page.getByRole("textbox", { name: "脑图节点文字" }).press("Escape");
    await captureObject("脑图节点");
    await page.keyboard.press("ControlOrMeta+k");
    await page.getByLabel("链接地址").fill("https://example.org/manual");
    await page.getByLabel("显示名称").fill("使用手册");
    await page.getByRole("button", { name: "插入", exact: true }).click();
    await captureObject("链接卡片");
    await props.getByRole("button", { name: "编辑链接" }).click();
    const edit = page.getByRole("dialog", { name: "编辑链接卡片" });
    await record("编辑链接卡片", edit);
    await edit.getByRole("button", { name: "取消" }).click();
    await page.getByLabel("白板本地文件").setInputFiles({
      name: "inventory.txt", mimeType: "text/plain", buffer: Buffer.from("inventory"),
    });
    await captureObject("附件");
    const target = await createDocumentFixture(request, "工具清单 " + id);
    try {
      await page.getByRole("button", { name: "更多工具", exact: true }).click();
      await page.getByRole("menuitem", { name: "在线文档" }).click();
      await page.getByLabel("搜索在线文档").fill(id);
      await page.getByRole("radio", { name: "工具清单 " + id }).check();
      await page.getByRole("button", { name: "插入", exact: true }).click();
      await captureObject("在线文档");
      await expect(page.getByRole("link", { name: "打开文档" })).toBeVisible();
    } finally { await deleteFixture(request, target); }
    await page.getByRole("button", { name: "添加评论 (C)", exact: true }).click();
    await area.click({ position: { x: 390, y: 420 } });
    const panel = page.getByRole("complementary", { name: "白板评论" });
    await record("添加评论", panel);
    await panel.getByLabel("评论内容").fill("检查此处");
    await panel.getByRole("button", { name: "发送评论" }).click();
    await expect(panel.getByLabel("回复内容")).toBeEnabled();
    await record("回复评论", panel);
    await panel.getByRole("button", { name: "解决评论" }).click();
    await expect(panel.getByRole("button", { name: "重新打开" })).toBeEnabled();
    await record("已解决的评论", panel);
    expect(await readArtifactRevision(request, id)).toBe(revision);
    await panel.getByRole("button", { name: "关闭评论" }).click();
    await page.getByRole("button", { name: "分区管理", exact: true }).click();
    const drawer = page.getByRole("complementary", { name: "分区管理" });
    await drawer.getByRole("button", { name: "＋ 新建分区" }).click();
    await expect.poll(() => readArtifactRevision(request, id)).toBe(++revision);
    await expect(drawer.getByRole("button", { name: "下移第 1 个分区" })).toBeEnabled();
    await record("分区管理（双分区）", drawer);
    await drawer.getByRole("button", { name: "▶ 分区演示" }).click();
    const playback = page.getByRole("region", { name: "分区演示控制栏" });
    await record("演示控制栏（首页）", playback);
    await playback.getByRole("button", { name: "下一分区 →" }).click();
    await playback.getByRole("button", { name: "▶ 自动轮播" }).click();
    await expect(playback.getByRole("button", { name: "⏸ 停止轮播" })).toBeVisible();
    await record("演示控制栏（末页轮播）", playback);
    await page.keyboard.press("Escape");
    await expect(playback).toBeHidden();
    expect(await readArtifactRevision(request, id)).toBe(revision);
    expect(errors).toEqual([]);
  } finally {
    await deleteFixture(request, { artifactId: id, revision: version });
  }
  // Omit volatile per-account file counts from option and scope labels.
  {
    const base = "http://127.0.0.1:8788/api/artifacts";
    const reference = await (await request.post(base, { data: { title: "收集引用采集", kind: "document" } })).json();
    const { id } = await (await request.post(base, { data: { title: "收集链接采集", kind: "spreadsheet" } })).json();
    try {
      await page.goto("/?doc=" + id);
      await page.getByRole("tab", { name: "协作" }).click();
      await page.getByRole("toolbar", { name: "协作" }).getByRole("button", { name: "收集表", exact: true }).click();
      const dialog = page.getByRole("dialog", { name: "收集表", exact: true });
      const recordMedia = recorder("表格");
      const photo = async (name: string) => {
        await dialog.getByLabel(name + "文件").setInputFiles({name:"sample.png",mimeType:"image/png",buffer:mediaPng});
        await expect(dialog.getByLabel(name + "说明")).toBeVisible();
      };
      await photo("封面");
      await photo("题目图片");
      await dialog.getByText("添加题目链接").click();
      await dialog.getByLabel("题目链接地址").fill("https://example.org/info");
      await dialog.getByText("插入在线文档").click();
      const chooser = page.getByRole("dialog", { name: "插入在线文档" });
      await chooser.locator('input[type=radio][value="' + reference.id + '"]').check();
      await recordMedia("收集表出题 · 在线文档", chooser, ["全部","最近查看","我的收藏","我的文档","搜索在线文档","显示文字","插入"]);
      await chooser.getByText("插入", {exact:true}).click();
      await expect(dialog.getByText("移除在线文档")).toBeVisible();
      await recordMedia("收集表出题 · 插入后", dialog, ["更换封面","移除封面","封面说明","更换题目图片","移除题目图片","题目图片说明","题目链接地址","题目链接文字","移除题目链接","更换在线文档","移除在线文档"]);
      await dialog.getByText("填写设置").click();
      await dialog.getByLabel("每个账号限填一次").uncheck();
      await dialog.getByLabel("允许填写者提交后修改答卷").check();
      await dialog.getByLabel("提醒未填写人员").check();
      await recordMedia("收集表设置 · 提醒", dialog, ["首次提醒时间","提醒周期"]);
      await dialog.getByLabel("提醒未填写人员").uncheck();
      await photo("结束页图片");
      await dialog.getByText("添加跳转链接").click();
      await dialog.getByLabel("跳转链接地址").fill("https://example.org/guide");
      await recordMedia("收集表设置 · 插入后", dialog, ["更换结束页图片","移除结束页图片","结束页图片说明","跳转链接地址","跳转链接文字","移除跳转链接"]);
      await dialog.getByRole("button", { name: "发布收集表", exact: true }).click();
      await expect(dialog.getByLabel("填写链接")).toBeVisible();
      const record = recorder("表格");
      await record("收集表统计", dialog, ["填写链接", "复制填写链接", "打开填写页 ↗", "刷新统计", "查看结果工作表", "暂停收集", "保存并更新"]);
      await page.goto(await dialog.getByLabel("填写链接").inputValue());
      const fill = page.locator(".collect-questions");
      await expect(fill.getByRole("button", { name: "提交答卷" })).toBeEnabled();
      await record("收集表填写", fill, ["提交答卷"]);
      expect(await readArtifactRevision(request, id)).toBe(2);
      await fill.getByRole("textbox",{name:"姓名"}).fill("采集");
      await fill.getByText("提交答卷").click();
      await expect(page.getByText("再填一份")).toBeVisible();
      await record("收集表填写 · 回执", page.locator(".collect-page"), ["再填一份","修改答卷"]);
      await page.getByRole("button",{name:"修改答卷"}).click();
      await record("收集表填写 · 改答", fill, ["取消修改","保存修改"]);
      expect(await readArtifactRevision(request, id)).toBe(3);
    } finally { await request.delete(base + "/" + id); await request.delete(base + "/" + reference.id); }
  }
  await page.goto("/");
  {
    const id=await uploadPdf(page);
    try{
      const record=recorder("PDF");
      const click=(name:string)=>pdfButton(page,name).click();
      const panel=page.getByRole("complementary",{name:"PDF 批注"});
      await expect(page.locator(".pdf-paper[data-ready=true]")).toBeVisible();
      await record("阅读与文件",page.locator(".pdf-studio>header"));
      await click("PDF 转 Office");
      const office=page.getByRole("dialog",{name:"PDF 转 Office"});
      await office.getByLabel("转换范围").selectOption("custom");
      await record("转 Office",office);
      await office.getByRole("button",{name:"取消"}).click();
      await expect(office).toBeHidden();
      await click("下一页");
      await selectPdfText(page,"Delivery");
      await record("工具栏",page.getByRole("toolbar",{name:"PDF 工具栏"}));
      await click("添加批注");
      await panel.getByLabel("批注内容").fill("对照原文");
      await record("批注",panel);
      await click("发布批注");
      await panel.getByLabel("回复内容").fill("已核对");
      await record("批注",panel,["回复内容","回复","解决批注","删除批注"]);
      await record("批注",panel,["查看原文"]);
      await click("解决批注");
      await expect(pdfButton(page,"重新打开")).toBeVisible();
      await record("批注",panel,["重新打开"]);
      await click("删除批注");
      await record("批注",panel,["取消删除","确认删除批注"]);
      await click("取消删除");
      await click("PDF 转图片");
      const dlg=page.getByRole("dialog",{name:"PDF 转图片"});
      await dlg.getByLabel("转换范围").selectOption("custom");
      await record("转图片",dlg);
    } finally { await request.delete(pdfRoot+"/"+id) }
  }
  {
    const base = "http://127.0.0.1:8788/api/artifacts";
    const {id}=await (await request.post(base,{data:{kind:"whiteboard",title:"流程图采集"}})).json();
    try {
      await page.goto("/?doc="+id);
      const record=recorder("白板");
      const click=(name:string)=>page.getByRole("button",{name,exact:true}).click();
      const pill=page.locator(".wb-top-left-pill");
      await record("画布工具",pill,["收起绘制工具栏","流程图工具"]);
      await click("收起绘制工具栏");
      await record("画布工具",pill,["展开绘制工具栏"]);
      await click("展开绘制工具栏");
      await click("流程图工具");
      await click("新建页面");
      await record("流程图 · 页面设置",page.getByRole("dialog",{name:"页面设置"}));
      await click("应用设置");
      await expect.poll(()=>readArtifactRevision(request,id)).toBe(2);
      const bar=page.getByRole("toolbar",{name:"流程图工具栏"});
      await record("流程图工具栏",bar);
      await click("插入泳池");
      await record("流程图 · 泳池设置",page.getByRole("dialog",{name:"泳池设置"}));
      await click("应用设置");
      await expect.poll(()=>readArtifactRevision(request,id)).toBe(3);
      await expect(bar.getByRole("button",{name:"编辑泳道"})).toBeEnabled();
      await record("流程图工具栏",bar,["编辑泳道"]);
    } finally { await request.delete(base+"/"+id); }
  }
  {
    const base = "http://127.0.0.1:8788/api/artifacts";
    const {id} = await (await request.post(base, {data:{kind:"spreadsheet",title:"智能表采集"}})).json();
    try {
      await page.goto("/?doc="+id);
      const record = recorder("表格");
      const d = page.getByRole("dialog",{name:"智能表",exact:true});
      const ed = page.getByRole("dialog",{name:"智能表编辑",exact:true});
      const click = (name:string) => d.getByRole("button",{name,exact:true}).click();
      const cancel = () => click("取消");
      const save = async () => {
        await click("保存");
        await expect(ed).toHaveCount(0);
        await expect(d.getByRole("button",{name:"返回工作表"})).toBeEnabled();
      };
      await page.locator(".ss__sheet-tab").first().click({button:"right"});
      await record("智能表 · 工作表菜单",page.getByRole("menu",{name:"工作表操作"}),["生成智能表"]);
      await page.locator(".ss__ctxmenu-overlay").click({position:{x:5,y:5}});
      await page.getByRole("button",{name:"新建智能表"}).click();
      await expect(d.locator("th")).toHaveCount(8);
      await expect(d.getByRole("button",{name:"返回工作表"})).toBeEnabled();
      await record("智能表 · 工具栏",d,["返回工作表","＋ 新增记录","视图设置","表格公告","数据统计","搜索记录","新建视图","仪表盘","自动化流程"]);
      await record("智能表 · 视图",d.locator("nav"),["表格"]);
      await record("智能表 · 列",d.locator("thead"));
      await click("表格公告");
      await record("智能表 · 公告",ed,["公告内容"]);
      await cancel();
      await click("设置列类型 状态");
      await record("智能表 · 列设置",ed,["列名","列类型","选项"]); expect(inventory.filter(c=>c.area==="智能表 · 列设置")).toHaveLength(3);
      await cancel();
      await click("＋ 新增记录");
      await record("智能表 · 新增记录",ed);
      await ed.getByLabel("事项").fill("样例");
      await save();
      const cellEditor = page.getByRole("dialog",{name:"智能表单元格",exact:true});
      for (const [index, label] of ["事项","状态","负责人","开始日期","截止日期","工时"].entries()) {
        await d.locator('[data-smart-cell="1:' + index + '"]').click();
        await record("智能表 · 单元格",cellEditor,index ? [label] : undefined);
        if (index === 0) {
          await cellEditor.getByText("粘贴多格").click();
          await cellEditor.getByLabel("粘贴内容").fill("示例\t进行中");
          await expect(cellEditor.getByText("确认粘贴")).toBeEnabled();
          await record("智能表 · 多格粘贴",cellEditor);
        }
        await cellEditor.getByText("取消编辑").click();
      }
      for (const [name, kind] of [["复核","checkbox"],["附件","image"]]) {
        await click("＋ 添加列");
        await ed.getByLabel("列名").fill(name);
        await ed.getByLabel("列类型").selectOption(kind);
        await save();
      }
      await d.locator('[data-smart-cell="1:6"]').click();
      await record("智能表 · 单元格",cellEditor,["复核"]);
      await cellEditor.getByText("取消编辑").click();
      await d.locator('[data-smart-cell="1:7"]').click();
      await cellEditor.getByLabel("附件").setInputFiles({name:"cover.png",mimeType:"image/png",buffer:mediaPng});
      await expect(cellEditor.getByText("移除图片")).toBeEnabled();
      await record("智能表 · 单元格",cellEditor,["附件","移除图片"]);
      expect(inventory.filter(c => c.area === "智能表 · 单元格")).toHaveLength(12);
      await cellEditor.getByText("取消编辑").click();
      await click("打开记录 1");
      await record("智能表 · 删除记录",ed,["删除记录"]);
      await click("删除记录");
      await record("智能表 · 删除记录确认",ed,["确认删除"]);
      await cancel();
      await click("视图设置");
      await record("智能表 · 视图设置",ed.locator("fieldset"));
      await cancel();
      await click("新建视图");
      await record("智能表 · 新建视图",d.locator(".st-choices"));
      await click("甘特视图");
      await record("智能表 · 甘特设置",ed,["日期字段","结束字段"]);
      await cancel();
      await click("新建视图");
      await click("日历视图");
      await save();
      await record("智能表 · 日历",d.locator(".st-calendar"),["上月","下月"]);
      await click("视图设置");
      await record("智能表 · 删除视图",ed,["删除视图"]);
      await click("删除视图");
      await record("智能表 · 删除视图确认",ed,["确认删除"]);
      await cancel();
      await click("新建视图");
      await click("表单视图");
      await save();
      await record("智能表 · 表单",d,["提交记录","开启新增提醒"]);
      await click("开启新增提醒");
      await expect(d.getByRole("button",{name:"管理新增提醒"})).toBeEnabled();
      await record("智能表 · 表单",d,["管理新增提醒"]);
      await click("管理新增提醒");
      await click("删除流程");
      await click("确认删除流程");
      await expect(d.locator(".st-rule")).toHaveCount(0);
      await expect(d.getByRole("button",{name:"返回工作表"})).toBeEnabled();
      const panelSave = async (label:string) => {
        await click(label);
        await expect(d.locator("dialog")).toHaveCount(0);
        await expect(d.getByRole("button",{name:"返回工作表"})).toBeEnabled();
      };
      await click("仪表盘");
      await record("智能表 · 仪表盘",d,["添加图表","查看明细"]);
      await click("添加图表");
      const chart=d.getByRole("dialog",{name:"图表设置"});
      await chart.getByLabel("汇总方式").selectOption("sum");
      await record("智能表 · 图表设置",chart);
      await panelSave("保存图表");
      await click("添加图表");
      await panelSave("保存图表");
      const plots=d.locator(".st-charts article");
      await record("智能表 · 仪表盘",plots.first(),["全宽","编辑图表","删除图表","后移图表"]);
      await record("智能表 · 仪表盘",plots.last(),["前移图表"]);
      await plots.first().locator(".st-key button").first().click();
      await record("智能表 · 仪表盘",d,["清除联动筛选"]);
      await plots.first().getByRole("button",{name:"全宽"}).click();
      await expect(plots.first()).toHaveClass("st-wide");
      await expect(plots.first().getByRole("button",{name:"半宽"})).toBeEnabled();
      await record("智能表 · 仪表盘",plots.first(),["半宽"]);
      await plots.first().getByRole("button",{name:"删除图表"}).click();
      await record("智能表 · 图表设置",chart,["确认删除图表"]);
      await cancel();
      await click("自动化流程");
      const flows=d.locator(".st-flows");
      await record("智能表 · 自动化流程",flows);
      await click("记录修改提醒");
      const rule=d.getByRole("dialog",{name:"流程设置"});
      await rule.getByLabel("筛选条件").selectOption("1");
      await rule.getByLabel("等于").selectOption("进行中");
      await record("智能表 · 流程设置",rule);
      await panelSave("保存流程");
      await record("智能表 · 自动化流程",flows.locator(".st-rule"));
      await panelSave("停用流程");
      await expect(d.getByRole("button",{name:"启用流程"})).toBeVisible();
      await record("智能表 · 自动化流程",flows,["启用流程"]);
      await click("删除流程");
      await record("智能表 · 流程设置",rule,["确认删除流程"]);
      await cancel();
      await click("返回工作表");
      await record("智能表 · 工作表",page.locator(".ss__sheetbar"),["新建智能表","打开智能表"]);
      expect(errors).toEqual([]);
    } finally {await request.delete(base+"/"+id);}
    await page.goto("/");
  }
  const workspace = recorder("工作台");
  await workspace("工作台新建", page.locator(".head-actions"));
  const createFile = page.getByRole("button", { name: "新建文件", exact: true });
  await createFile.click();
  await workspace("创建类型", page.getByRole("tablist", { name: "创建类型" }));
  await workspace("在线文档", page.getByRole("tabpanel", { name: "在线文档" }));
  await page.getByRole("tab", { name: "模板新建" }).click();
  await workspace("模板新建", page.getByRole("tabpanel", { name: "模板新建" }));
  await createFile.click();
  await expect(page.getByRole("dialog", { name: "新建文件类型" })).toBeHidden();
  await workspace("文件筛选栏", page.locator(".home-toolbar"));
  await workspace("视图范围", page.getByRole("tablist", { name: "视图范围" }));
  for (const label of ["按类型筛选", "按修改时间筛选", "排序方式"]) {
    await page.getByRole("combobox", { name: label }).click();
    const options = page.getByRole("listbox", { name: label });
    await workspace(label, options);
    await page.keyboard.press("Escape");
    await expect(options).toBeHidden();
  }
  const pageKey = randomUUID();
  const temporary = [];
  try {
    for (let i = 0; i < 21; i++) temporary.push(await createDocumentFixture(request, pageKey + " " + i));
    await page.getByRole("searchbox", { name: "搜索文件" }).fill(pageKey);
    await page.getByRole("button", { name: "高级搜索", exact: true }).click();
    const search = page.getByRole("dialog", { name: "高级搜索" });
    await expect(search.getByRole("link")).toHaveCount(20);
    await workspace("高级搜索", search, ["关闭高级搜索", "搜索关键词", "搜索", "搜索位置", "文件类型", "修改时间",
      "文件范围", "文件来源", "创建模板", "所有者", "重置条件", "上一页", "下一页"]);
    for (const field of ["搜索位置", "文件类型", "修改时间", "文件范围", "文件来源", "创建模板"]) {
      await workspace("高级搜索 · " + field, search.getByRole("combobox", { name: field }));
    }
    await search.getByRole("button", { name: "关闭高级搜索" }).click();
    const base = "http://127.0.0.1:8788/api/artifacts";
    const folder = await (await request.post(base + "/folders", {data:{name:pageKey}})).json();
    const dir = await mkdtemp(join(tmpdir(), "inventory-folders-"));
    const dialog = page.locator("dialog.folder-dialog");
    const button = (name: string) => page.getByRole("button",{name,exact:true});
    const cancel = async () => {
      await dialog.getByText("取消",{exact:true}).click();
      await expect(dialog).toBeHidden();
    };
    const cleanup: string[] = [folder.id];
    try {
      // Entering folders must include fixtures created since the initial list request.
      await page.getByRole("tab", { name: "文件夹", exact: true }).click();
      const panel = page.getByRole("region", { name: "个人文件夹" });
      const manage = button("管理文件夹 " + pageKey);
      await expect(manage).toBeVisible();
      await workspace("个人文件夹", panel.locator("header"));
      await workspace("文件夹条目", panel.locator(".folder-tile").filter({has:manage}));
      await button("新建文件夹").click();
      await dialog.getByLabel("文件夹名称").fill("测试");
      await workspace("新建文件夹", dialog);
      await cancel();
      for (const [action, title] of [["重命名","重命名文件夹"],["移动到","移动文件夹"],["删除文件夹","删除文件夹"]]) {
        await manage.click();
        const popup = page.getByRole("menu", {name:"文件夹操作"});
        if (action === "重命名") await workspace("文件夹操作", popup);
        await popup.getByRole("menuitem", {name:action,exact:true}).click();
        await workspace(title, dialog);
        await cancel();
      }
      const row = page.locator(".table__body .row").filter({hasText:pageKey}).first();
      await workspace("文件表格", row, ["移动到"]);
      await row.getByText("移动到").click();
      await dialog.getByLabel("目标位置").selectOption(folder.id);
      await workspace("移动文件", dialog);
      await cancel();
      await button("卡片").click();
      await workspace("文件卡片", page.locator(".doc-card").filter({hasText:pageKey}).first(), ["移动到"]);
      await writeFile(join(dir,"资料.docx"), await readFile(new URL("../../../../fixtures/minimal.docx",import.meta.url)));
      await page.evaluate(() => Object.defineProperty(window, "showDirectoryPicker", { configurable: true, value: undefined }));
      const [chooser] = await Promise.all([page.waitForEvent("filechooser"), button("导入文件夹").click()]);
      await chooser.setFiles(dir);
      await workspace("导入文件夹", dialog);
      const folderCreated = page.waitForResponse(r=>r.url().endsWith("/api/artifacts/folders") && r.request().method()==="POST");
      const uploaded = page.waitForResponse(r=>r.url().endsWith("/api/artifacts/import") && r.request().method()==="POST");
      await button("开始导入").click();
      const created = await (await folderCreated).json();
      cleanup.push(created.id);
      expect(created.name).toBe(basename(dir));
      const meta = await (await uploaded).json();
      temporary.push({artifactId:meta.id, revision:meta.version});
      await expect(button("查看文件夹")).toBeVisible();
      await workspace("文件夹导入结果", dialog);
      await button("查看文件夹").click();
    } finally {
      for (const id of cleanup) await request.delete(base + "/folders/" + id + "?version=1");
      await rm(dir,{recursive:true,force:true});
    }
  } finally {
    for (const file of temporary) await deleteFixture(request, file);
  }
  // Use a private fixture space. Opening forms never mutates the fixture file.
  const apiRoot = "http://127.0.0.1:8788/api/artifacts";
  const signed = Boolean(process.env.SHEET_TEST_KEY);
  const ownerHeaders = actorHeaders(signed ? "dev-user" : "inventory-" + pageKey);
  const member = signed ? "design-02" : "inventory-guest-" + pageKey;
  const visitor = await browser.newPage({ baseURL, viewport: { width: 1440, height: 960 },
    ...actorSession(actorHeaders(member)) });
  visitor.on("pageerror", error => errors.push(error.message));
  const team = await (await request.post(apiRoot + "/spaces", { headers: ownerHeaders, data: { name: pageKey } })).json();
  const teamUrl = apiRoot + "/spaces/" + team.id;
  let ownedId: string | undefined;
  let notificationId: string | undefined;
  try {
    for (const [i, action] of [
      { op: "setMember", userId: member, role: "viewer" },
      { op: "createFolder", name: "归档" },
    ].entries()) {
      expect((await request.patch(teamUrl, { headers: ownerHeaders, data: { version: i + 1, action } })).ok()).toBeTruthy();
    }
    const meta = await (await request.post(apiRoot, { headers: ownerHeaders, data: { kind: "document", title: "共享示例", spaceId: team.id } })).json();
    ownedId = meta.id;
    const panel = page.getByRole("region", { name: "共享空间" });
    const dialog = panel.getByRole("dialog");
    const click = (name: string) => panel.getByRole("button", { name, exact: true }).click();
    await signInAs(page, ownerHeaders);
    await page.goto("/?space=");
    await expect(panel.getByRole("button", { name: "打开空间 " + pageKey })).toBeVisible();
    await workspace("空间导航", panel.locator("header"));
    await click("新建共享空间");
    await workspace("新建共享空间", dialog);
    await click("取消");
    await click("打开空间 " + pageKey);
    await workspace("空间管理", panel.getByRole("group", { name: "空间管理" }));
    await workspace("空间操作", panel.getByRole("group", { name: "空间操作" }));
    await workspace("空间条目", panel.locator(".space-list"), ["管理目录", "移动文件", "移出空间"]);
    for (const name of ["空间成员","重命名空间","新建空间文件","新建空间文件夹","添加已有文件","导入空间文件","管理目录","移动文件"]) {
      await click(name);
      const title = await dialog.getAttribute("aria-label");
      await workspace(title!, dialog);
      await click("取消");
      await expect(dialog).toBeHidden();
    }
    await visitor.goto(page.url());
    const memberPanel = visitor.getByRole("region", { name: "共享空间" });
    await expect(memberPanel.getByRole("button", { name: "退出空间" })).toBeVisible();
    await workspace("空间成员视图", memberPanel.getByRole("group", { name: "空间管理" }));
    const board = await (await request.post(apiRoot, {headers:ownerHeaders,data:{kind:"whiteboard",title:"通知样本"}})).json();
    notificationId = board.id;
    const boardUrl = apiRoot + "/" + board.id;
    expect((await request.put(boardUrl + "/collaborators/" + member, {
      headers:ownerHeaders, data:{ role:"viewer" },
    })).ok()).toBeTruthy();
    for (let i=0;i<10;i++) {
      const message = await request.post(boardUrl + "/reviews", {headers:ownerHeaders, data:{
        threadId:randomUUID(), messageId:randomUUID(), mentions:[member], body:"测试提及",
        anchor:{version:1,revision:1,x:i,y:i},
      }});
      expect(message.ok(),await message.text()).toBeTruthy();
    }
    await workspace("通知入口", visitor.locator(".topbar-tools-pod"), ["协作通知"]);
    await visitor.getByRole("button",{name:"协作通知",exact:true}).click();
    const inbox = visitor.getByRole("dialog",{name:"协作通知"});
    await expect(inbox.getByRole("link")).toHaveCount(10);
    await workspace("通知中心",inbox,
      ["刷新通知","关闭通知","桌面通知","全部通知","未读通知","本页全部已读","标记已读","上一页通知","下一页通知"]);
    await inbox.getByRole("button",{name:"关闭通知"}).click();
    expect(await readArtifactRevisionWithOwner()).toBe(meta.version);
    async function readArtifactRevisionWithOwner() {
      return (await (await request.get(apiRoot + "/" + meta.id, { headers: ownerHeaders })).json()).version;
    }
  } finally {
    await visitor.context().close();
    await page.setExtraHTTPHeaders({});
    const list = await (await request.get(apiRoot + "/spaces", { headers: ownerHeaders })).json();
    const version = list.spaces.find((item: { id: string }) => item.id === team.id)?.version;
    if (version) await request.patch(teamUrl, { headers: ownerHeaders, data: { version, action: { op: "dissolve" } } });
    if (notificationId) await request.delete(apiRoot + "/" + notificationId, { headers: ownerHeaders });
    if (ownedId) await request.delete(apiRoot + "/" + ownedId, { headers: ownerHeaders });
  }
  // Separate contexts prevent connectivity changes from affecting the workspace fixtures.
  for (const kind of Object.keys(offlineEditors) as (keyof typeof offlineEditors)[]) {
    const offline = await browser.newPage({ baseURL, viewport: { width: 1440, height: 960 } });
    offline.on("pageerror", error => errors.push(error.message));
    const record = recorder(offlineEditors[kind]);
    const id = await create(request, kind);
    try {
      if (kind === "document" || kind === "spreadsheet") {
        offline.on("dialog", dialog => void dialog.accept());
        await offline.goto("/?doc=" + id);
        const target = offline.locator(kind === "document" ? ".block-row__content" : "[data-cell='0:0']").first();
        await expect(target).toBeVisible();
        // The grid can be visible before the offline engine has been cached.
        if (kind === "spreadsheet") await expect(offline.locator("html")).toHaveAttribute("data-offline-shell", "ready");
        await offline.context().setOffline(true);
        if (kind === "document") await target.fill("待同步正文");
        else {
          await target.dblclick();
          const input = offline.locator("input.ss-grid__editor");
          await input.fill("待同步数据");
          await input.press("Enter");
          await expect(target).toHaveText("待同步数据");
        }
      } else {
        await prepare(offline, request, id, kind);
        await offline.context().setOffline(true);
        await editor(offline, kind).fill("待同步内容");
        await commit(offline, kind);
      }
      await expect(offline.getByRole("button", { name: "下载本地草稿" })).toBeVisible();
      if (kind === "document") {
        await record("离线同步", offline.locator(".editor__topbar"), ["下载本地草稿"]);
      } else {
        const panel = offline.getByLabel("离线同步");
        await record("离线同步", panel);
        await panel.getByRole("button", { name: "收起同步提示" }).click();
        await expect(panel.getByRole("button", { name: "展开同步提示" })).toBeVisible();
        await record("离线同步 · 已收起", panel);
      }
    } finally {
      await offline.context().close();
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  }
  expect(errors).toEqual([]);
  const body = [
    "# AgentBuff Office 桌面工具栏实测清单", "",
    "由 web/apps/editor/e2e/toolbar-inventory.spec.ts 在 Chromium 1440×960 下生成，文档“开始”主栏用 1920×960 展开六张样式卡片。新建空白文件，文档定位首段并展开分栏、底纹、文档水印、页码与页眉页脚、目录设置和单页分页预览。另在独立文档选中两字，记录划词快捷工具栏及八种下划线，再记录大纲侧栏、智能大纲与折叠操作，同类目录项和建议各取首项。表格定位 A1，采集批注列表、新建、讨论、解决、同格多条批注预览、混合选区的批量链接与在线文档、右键插入、插入单元格、删除单元格菜单。另用独立脑图和幻灯片记录评论列表、新建、回复、解决状态及主题与画布右键、导图结构、主题风格、标记、备注、链接、公式、图表、形状、表格、模板、统一字体、页面比例和切换时长。另用独立表格记录导入策略、Excel 导入报告、链接、文档选择器、图片预览、附件详情和三种媒体右键菜单。在独立文档中插入 2 × 2 表格和 SVG 图片，检查选区浮栏、行列右键、插删、对齐、框线菜单、边框设置、图片尺寸手柄、裁剪、翻转、题注和替代文本。在独立白板中依次创建十二个对象，记录属性栏、图形二级菜单、右键和三对象多选。PDF 使用三页原件采集翻页、选字、批注、讨论、删除、图片导出和转 Office。白板另记录流程图页面和泳池设置、分区管理、演示控制栏、更多工具、链接编辑、分享授权、评论列表、添加、回复与解决后的状态。文档选择器中随账号变化的候选项不计入清单。ᵈ 表示该状态下禁用。名称来自界面标签、提示或文字。重复入口分别计数。", "",
    "在独立浏览器中断网编辑五类文件，记录本地草稿下载与同步提示。测试采集工作台新建、导入、模板、筛选栏、共享空间与成员管理、高级搜索及分页、五类文件的配色菜单和文档偏好中的配色选项。测试点击各一级标签，展开表格功能区可用的弹出菜单、分享与保护面板、五类分享二维码、成员权限、安全设置和水印样式、协作通知筛选与翻页和五类文件的版本命名表单，并检查切换状态、页面异常与文件版本。下表只证明入口存在，未逐项执行按钮或遍历全部子菜单。功能效果见[对照记录](tencent-docs-comparison.md)。", "",
    "| 编辑器 | 区域 | 控件数 | 按界面顺序列出的控件 |", "| --- | --- | ---: | --- |", ...rows, "",
  ].join("\n");
  // Keep each observation intact even when a label contains a list separator.
  await info.attach("toolbar-controls.json", { body: JSON.stringify(inventory, null, 2), contentType: "application/json" });
  await info.attach("toolbar-inventory.md", { body, contentType: "text/markdown" });
  const baseline = new URL("../../../quality/toolbar-inventory.md", import.meta.url);
  if (process.env.OO_UPDATE_TOOLBAR_INVENTORY === "1") {
    await writeFile(baseline, body);
  } else {
    const expected = (await readFile(baseline, "utf8")).split(/\r?\n/).filter(line => /^\| .+ \| .+ \| \d+ \|/.test(line));
    expect(rows, "工具栏入口或禁用状态变化，请核对差异后更新清单").toEqual(expected);
  }
});
