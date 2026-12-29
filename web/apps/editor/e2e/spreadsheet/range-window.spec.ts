import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { randomUUID } from "node:crypto";
import { checkedControl } from "../support/toolbarChecks.js";
const api = "/api/artifacts";
const sheetId = "sheet-1";
const root = (id: string) => api + "/" + id;
const value = (row: number, column: number, v: unknown) => ({ type: "setCell", sheetId, row, column, value: v });
async function save(
  request: APIRequestContext,
  id: string,
  baseRevision: number,
  inputs: Record<string, unknown>[],
) {
  const transactionId = randomUUID();
  const res = await request.post(root(id) + "/transactions", {
    headers: { "If-Match": '"' + baseRevision + '"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1,
      transactionId,
      intentId: randomUUID(),
      artifactId: id,
      actorId: "range-tests",
      origin: "local",
      baseRevision,
      commands: inputs.map((payload) => ({
        typeId: "spreadsheet." + payload.type,
        commandId: randomUUID(),
        payload,
      })),
    },
  });
  expect(res.ok(), await res.text()).toBeTruthy();
}
const ids: string[] = [];
async function create(request: APIRequestContext, title: string) {
  const response = await request.post(api, { data: { kind: "spreadsheet", title } });
  expect(response.ok()).toBe(true);
  const id: string = (await response.json()).id;
  ids.push(id);
  return id;
}
test.afterEach(async ({ request }) => {
  for (const id of ids.splice(0)) await request.delete(root(id));
});

async function picker(page: Page, request: APIRequestContext, peer = false) {
  const source = await create(request, "源窗口");
  const dest = await create(request, "区域汇总");
  await save(request, source, 1, [value(0,0,"华东"),value(1,1,42)]);
  if (peer) {
    const user = "range-window-viewer";
    for (const [id,role] of [[source,"viewer"],[dest,"editor"]]) {
      expect((await request.put(root(id)+"/collaborators/"+user,{data:{role}})).ok()).toBeTruthy();
    }
    await page.setExtraHTTPHeaders({"x-oo-user":user});
  }
  await page.goto("/?doc="+dest);
  await page.locator('[data-cell="0:0"]').click();
  await page.getByRole("tab", {name:"公式",exact:true}).click();
  await page.getByRole("button", {name:"查找与引用",exact:true}).click();
  await page.locator(".ssr__fn-option").getByText("IMPORTRANGE",{exact:true}).click();
  await page.getByRole("button",{name:"选择源表格"}).click();
  const dialog = page.getByRole("dialog",{name:"跨文件引用"});
  await dialog.getByLabel("源表格",{exact:true}).selectOption(source);
  const input = dialog.getByLabel("引用区域");
  const open = async () => {
    const launch = dialog.getByRole("button",{name:"在新窗口选择区域"});
    await expect(launch).toBeEnabled();
    await expect(dialog.getByLabel("源表格",{exact:true})).toHaveValue(source);
    const [popup] = await Promise.all([page.waitForEvent("popup"), launch.click()]);
    await expect(popup.getByRole("table")).toBeVisible();
    return popup;
  };
  return {source, dialog, input, open};
}

test("源表窗口反向拖选，跨页扩选与整列，取消不覆盖，确认填入公式", async ({page, request}) => {
  const {dialog,input,open} = await picker(page,request);
  const popup = await open();
  await expect(popup.getByLabel("A1",{exact:true})).toHaveText("华东");
  await expect(popup.getByLabel("B2",{exact:true})).toHaveText("42");
  await popup.getByLabel("B2",{exact:true}).dragTo(popup.getByLabel("A1",{exact:true}));
  await expect(popup.locator("output")).toHaveText("A1:B2");
  await popup.getByText("下一页",{exact:true}).click();
  await popup.getByLabel("B21",{exact:true}).click({modifiers:["Shift"]});
  await expect(popup.locator("output")).toHaveText("B2:B21");
  await popup.getByRole("columnheader",{name:"C",exact:true}).dragTo(popup.getByRole("columnheader",{name:"A",exact:true}));
  await expect(popup.locator("output")).toHaveText("A:C");
  await Promise.all([popup.waitForEvent("close"), popup.getByText("取消").click()]);
  await expect(input).toHaveValue("A1");
  const second = await open();
  await second.getByLabel("C4",{exact:true}).dragTo(second.getByLabel("B2",{exact:true}));
  await Promise.all([second.waitForEvent("close"), second.getByText("使用选区").click()]);
  await expect(input).toHaveValue("B2:C4");
  checkedControl("表格", "跨文件引用", "在新窗口选择区域");
  await dialog.getByText("填入公式").click();
  await expect(page.getByRole("textbox",{name:"公式栏",exact:true})).toHaveValue(/!B2:C4"\)$/);
});

test("跨窗口预览更新后需复核，源表被移除时清空预览且禁止确认", async ({page,request}) => {
  const {source,input,open} = await picker(page,request);
  const popup = await open();
  await popup.getByLabel("B2",{exact:true}).click();
  await save(request,source,2,[value(1,1,99)]);
  const apply = popup.getByText("使用选区");
  await apply.click();
  await expect(popup.getByRole("alert")).toContainText("重新确认");
  await expect(popup.getByLabel("B2",{exact:true})).toHaveText("99");
  await expect(input).toHaveValue("A1");
  expect((await request.delete(root(source))).ok()).toBeTruthy();
  await apply.click();
  await expect(popup.getByRole("alert")).toContainText("复制权限");
  await expect(popup.getByRole("table")).toHaveCount(0);
  await expect(apply).toBeDisabled();
  await expect(input).toHaveValue("A1");
});

test("源表查看者在选区窗口内被禁复制，不能继续查看预览或带回地址",async ({page,request}) => {
  test.skip(process.env.OO_TRUST_USER_HEADER!=="1","需要本地多账号测试环境");
  const {source,input,open,dialog} = await picker(page,request,true);
  const popup = await open();
  await popup.getByLabel("B2",{exact:true}).click();
  const url = root(source)+"/security";
  const settings = await (await request.get(url)).json();
  expect((await request.put(url,{data:{...settings,allowCopy:false}})).ok()).toBeTruthy();
  await popup.getByText("使用选区").click();
  await expect(popup.getByRole("alert")).toContainText("复制权限");
  await expect(popup.getByText("华东")).toHaveCount(0);
  await expect(popup.getByText("使用选区")).toBeDisabled();
  await expect(input).toHaveValue("A1");
  await popup.getByText("取消").click();
  await dialog.getByText("填入公式").click();
  await expect(dialog.getByRole("alert")).toContainText("复制权限");
  await expect(dialog).toBeVisible();
});
