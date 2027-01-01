import { actorHeaders, signInAs } from "./support/officeIdentity.js";
import { randomUUID } from "node:crypto";
import { mkdtemp, mkdir, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, test, type Page } from "@playwright/test";
import { checkedControl } from "./support/toolbarChecks.js";

const root = "http://127.0.0.1:8788/api/artifacts";
const mark = (area: string, ...labels: string[]) => labels.forEach(label => checkedControl("工作台", area, label));
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const open = (page: Page, name: string) => button(page, "打开文件夹 " + name);
const create = async (page: Page, name: string, viaMenu = false) => {
  if (viaMenu) {
    await button(page, "新建文件").click();
    await page.getByRole("menuitem", { name: /新建文件夹/ }).click();
  } else await button(page, "新建文件夹").click();
  const dialog = page.getByRole("dialog", { name: "新建文件夹" });
  await dialog.getByLabel("文件夹名称").fill(name);
  await dialog.getByText("创建", { exact: true }).click();
  await expect(open(page, name)).toBeVisible();
  mark(viaMenu ? "在线文档" : "个人文件夹", "新建文件夹");
  mark("新建文件夹","文件夹名称","创建");
};
const menu = async (page: Page, name: string, action: string, right = false) => {
  if (right) await open(page, name).click({ button: "right" });
  else await button(page, "管理文件夹 " + name).click();
  await page.getByRole("menuitem", { name: action, exact: true }).click();
};

test("跨层目录的创建、右键改名、移动、删除保留子目录和文件，刷新后位置一致", async ({ page, request }, info) => {
  test.setTimeout(80000);
  const headers = actorHeaders("folders-" + randomUUID());
  await signInAs(page, headers);
  await page.goto("/");
  await create(page, "产品设计", true);
  await create(page, "团队周报");
  await create(page, "资料归档");
  await create(page, "研发计划");
  await button(page,"新建文件夹").click();
  await button(page,"取消").click();
  await expect(page.getByRole("dialog")).toHaveCount(0);
  mark("新建文件夹","取消");
  await menu(page,"产品设计","重命名",true);
  await button(page,"取消").click();
  await expect(open(page,"产品设计")).toBeVisible();
  await menu(page,"产品设计","重命名",true);
  await page.getByLabel("文件夹名称").fill("团队周报");
  await button(page,"保存").click();
  await expect(page.getByRole("alert")).toContainText("同名");
  await page.getByLabel("文件夹名称").fill("设计评审");
  await button(page,"保存").click();
  await expect(open(page,"设计评审")).toBeVisible();
  mark("文件夹操作","重命名");
  mark("重命名文件夹","取消","文件夹名称","保存");
  await open(page,"设计评审").click();
  await create(page,"界面稿");
  mark("文件夹条目","打开文件夹","管理文件夹");
  const original = page.url();
  const id = new URL(original).searchParams.get("folder");
  const file = await (await request.post(root, { headers, data: { kind:"document", title:"首页交互说明", folderId:id } })).json();
  await page.getByRole("tab", { name: /全部文件/ }).click();
  await page.getByRole("tab", { name: "文件夹", exact: true }).click();
  await open(page,"设计评审").click();
  await expect(page.locator(".row__title")).toHaveText("首页交互说明");
  await page.reload();
  await expect(page.locator(".row__title")).toHaveText("首页交互说明");
  await button(page,"我的文件夹").click();
  await menu(page,"设计评审","移动到");
  const dest = page.getByLabel("目标位置");
  await expect(dest.locator("option", { hasText:"设计评审 / 界面稿" })).toHaveJSProperty("disabled", true);
  await button(page,"取消").click();
  await expect(open(page,"设计评审")).toBeVisible();
  await menu(page,"设计评审","移动到");
  await dest.selectOption({ label: "资料归档" });
  await button(page,"确认移动").click();
  await expect(open(page,"设计评审")).toHaveCount(0);
  await open(page,"资料归档").click();
  await expect(open(page,"设计评审")).toBeVisible();
  mark("文件夹操作","移动到");
  mark("移动文件夹","目标位置","确认移动","取消");
  await menu(page,"设计评审","删除文件夹");
  await button(page,"取消").click();
  await expect(open(page,"设计评审")).toBeVisible();
  await menu(page,"设计评审","删除文件夹");
  await button(page,"确认删除").click();
  await expect(open(page,"界面稿")).toBeVisible();
  await expect(page.locator(".row__title")).toHaveText("首页交互说明");
  mark("文件夹操作","删除文件夹");
  mark("删除文件夹","确认删除","取消");
  await page.reload();
  await expect(open(page,"界面稿")).toBeVisible();
  await page.screenshot({ path: info.outputPath("folders.png") });
  await button(page,"移动到").click();
  await button(page,"取消").click();
  await expect(page.locator(".row__title")).toHaveText("首页交互说明");
  await button(page,"移动到").click();
  await dest.selectOption({label:"团队周报"});
  await button(page,"确认移动").click();
  await expect(page.locator(".row__title")).toHaveCount(0);
  await button(page,"我的文件夹").click();
  await open(page,"团队周报").click();
  await expect(page.locator(".row__title")).toHaveText("首页交互说明");
  mark("文件表格","移动到");
  mark("移动文件","目标位置","确认移动","取消");
  await button(page,"卡片").click();
  await button(page,"移动到").click();
  await dest.selectOption({ value:"root" });
  await button(page,"确认移动").click();
  await expect(page.locator(".doc-card__title-row h3")).toHaveCount(0);
  await button(page,"我的文件夹").click();
  await expect(page.locator(".doc-card__title-row h3")).toHaveText("首页交互说明");
  mark("文件卡片","移动到");
  mark("个人文件夹","我的文件夹");
  const meta = await (await request.get(root+"/"+file.id, { headers })).json();
  expect(meta.version).toBe(1);
  await request.delete(root+"/"+file.id,{ headers });
});

test("从目录中新建、模板写入与整夹导入保留子目录、原件和失败清单", async ({page, request}, info) => {
  test.setTimeout(90000);
  const headers = actorHeaders("import-" + randomUUID());
  const created = new Set<string>();
  page.on("response", async response => {
    if (response.request().method() !== "POST" || !response.ok()) return;
    if (!["/api/artifacts","/api/artifacts/import"].includes(new URL(response.url()).pathname)) return;
    const { id } = await response.json();
    created.add(id);
  });
  await signInAs(page, headers);
  await page.goto("/");
  await page.getByRole("tab", { name: "文件夹", exact:true }).click();
  await expect(button(page,"新建文件夹")).toBeEnabled();
  mark("视图范围","文件夹");
  await create(page,"年度计划");
  await open(page,"年度计划").click();
  const url = page.url();
  const parent = new URL(url).searchParams.get("folder");
  const dir = await mkdtemp(join(tmpdir(),"ab-tree-"));
  const top = join(dir,"春季项目");
  const original = await readFile(new URL("../../../../fixtures/minimal.docx",import.meta.url));
  try {
    const list = async () => (await (await request.get(root+"/folders",{ headers })).json()).placements;
    for (const template of [false,true]) {
      await button(page,"新建文件").click();
      if (template) await page.getByRole("tab",{name:"模板新建"}).click();
      await page.getByRole("tabpanel").getByText(template ? "会议纪要" : "文档",{exact:true}).click();
      await page.waitForURL(u => u.searchParams.has("doc"));
      const id = new URL(page.url()).searchParams.get("doc");
      expect(await list()).toContainEqual({artifactId:id,folderId:parent});
      await button(page, "返回文档列表").click();
      await expect(page).toHaveURL(url);
      await expect(button(page,"年度计划")).toBeVisible();
    }
    await mkdir(join(top,"预算"),{recursive:true});
    await writeFile(join(top,"提案.docx"),original);
    await writeFile(join(top,"预算","复核.docx"),original);
    await writeFile(join(top,"备注.invalid"),"不支持");
    // Exercise the FileList fallback independently from directory handles.
    await page.evaluate(() => Object.defineProperty(window, "showDirectoryPicker", { configurable: true, value: undefined }));
    const upload = async () => {
      const [chooser] = await Promise.all([page.waitForEvent("filechooser"),button(page,"导入文件夹").click()]);
      await chooser.setFiles(top);
      await expect(page.getByRole("dialog")).toContainText("3 个文件");
    };
    await upload();
    await button(page,"取消").click();
    await expect(open(page,"春季项目")).toHaveCount(0);
    await upload();
    await button(page,"开始导入").click();
    await expect(page.getByRole("status").filter({hasText:"已导入"})).toContainText("已导入 2 个文件，失败 1 个");
    await expect(page.getByRole("dialog")).toContainText("备注.invalid");
    await button(page,"查看文件夹").click();
    await expect(open(page,"预算")).toBeVisible();
    await expect(page.locator(".row__title")).toContainText("提案");
    await open(page,"预算").click();
    await expect(page.locator(".row__title")).toContainText("复核");
    const leaf = new URL(page.url()).searchParams.get("folder");
    const files: {artifactId:string;folderId:string}[] = await list();
    const uploaded = files.find(p=>p.folderId===leaf)!;
    expect((await (await request.get(root+"/"+uploaded.artifactId+"/source",{headers})).body()).equals(original)).toBeTruthy();
    await button(page,"年度计划").click();
    await expect(open(page,"春季项目")).toBeVisible();
    await page.screenshot({path:info.outputPath("folder-import.png")});
    mark("个人文件夹","导入文件夹");
    mark("导入文件夹","取消","开始导入");
    mark("文件夹导入结果","查看文件夹");
  } finally {
    await rm(dir,{recursive:true,force:true});
    for (const id of created) await request.delete(root+"/"+id,{headers});
  }
});

test("其他会话改名后旧操作被拒绝，断网不把目录内文件展示为根目录文件", async ({page, request}) => {
  const headers = actorHeaders("parallel-" + randomUUID());
  await signInAs(page, headers);
  const folder = await (await request.post(root + "/folders", { headers, data: { name:"研发周报" } })).json();
  const file = await (await request.post(root, { headers, data: {kind:"document",title:"内部样本",folderId:folder.id} })).json();
  try {
    await page.goto("/?folder=root");
    await menu(page,"研发周报","删除文件夹",true);
    const edit = await request.patch(root+"/folders/"+folder.id,{ headers, data: {op:"rename",name:"研发月报",version:1} });
    expect(edit.ok()).toBeTruthy();
    await button(page,"确认删除").click();
    await expect(page.getByRole("alert")).toContainText("已变更");
    await page.keyboard.press("Escape");
    await button(page,"刷新文件列表").click();
    await expect(open(page,"研发月报")).toBeVisible();
    await expect(page.getByText("内部样本",{exact:true})).toHaveCount(0);
    await page.context().setOffline(true);
    await button(page,"刷新文件列表").click();
    await expect(page.getByText(/无法读取文件夹/)).toBeVisible();
    await expect(page.getByText("内部样本",{exact:true})).toHaveCount(0);
    await page.context().setOffline(false);
    await button(page,"刷新文件列表").click();
    await open(page,"研发月报").click();
    await expect(page.locator(".row__title")).toHaveText("内部样本");
  } finally {
    await page.context().setOffline(false);
    await request.delete(root+"/"+file.id,{headers});
    await request.delete(root+"/folders/"+folder.id+"?version=2",{headers});
  }
});

test("目录句柄保留多层空目录，失败文件不影响其他目录，重名不合并", async ({ page }) => {
  await signInAs(page, actorHeaders("empties-" + randomUUID()));
  await page.addInitScript(() => {
    function folder(name: string, children: unknown[] = []) {
      return { name, kind: "directory", async *values() { yield* children; } };
    }
    Object.defineProperty(window, "showDirectoryPicker", { configurable: true, value: async () =>
      folder("整夹", [folder("空目录"), folder("资料", [folder("未归档")]),
        { kind: "file", name: "撤权.docx", getFile: async () => { throw new Error("文件读取失败"); } }]) });
  });
  await page.goto("/");
  await page.getByRole("tab", { name: "文件夹", exact: true }).click();
  const choose = async () => {
    await button(page, "导入文件夹").click();
    await expect(page.getByRole("dialog")).toContainText("3 个子目录");
  };
  await choose();
  await button(page, "取消").click();
  await expect(open(page, "整夹")).toHaveCount(0);
  await choose();
  await button(page, "开始导入").click();
  await expect(page.getByRole("dialog")).toContainText("撤权.docx · 导入失败");
  await button(page, "查看文件夹").click();
  await expect(open(page, "空目录")).toBeVisible();
  await open(page, "资料").click();
  await page.reload();
  await expect(open(page, "未归档")).toBeVisible();
  await button(page, "我的文件夹").click();
  await choose();
  await button(page, "开始导入").click();
  await expect(page.getByRole("dialog").getByRole("alert")).toBeVisible();
  await button(page, "取消").click();
  await expect(open(page, "整夹")).toHaveCount(1);
});
