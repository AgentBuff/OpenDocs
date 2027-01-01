import { actorHeaders, actorSession, hasTestIdentities } from "../support/officeIdentity.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { expect, test, type Page } from "@playwright/test";
import type { SceneElement, SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";

const base = "http://127.0.0.1:8788/api/artifacts";
const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const editor = (page: Page) => page.getByRole("textbox", { name: "脑图节点文字" });
const node = (page: Page, name: string) => page.getByRole("group", { name: "脑图节点 " + name, exact: true });
const canvas = (page: Page) => page.getByLabel("白板画布", { exact: true });
const board = test.extend<{ board: { id: string; read: () => Promise<{ revision: number; elements: SceneElement[] }> } }>({
  board: async ({ page, request }, use) => {
    const response = await request.post(base, { data: { kind: "whiteboard", title: "春季新品 · 项目规划" } });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json();
    const read = async () => {
      const { artifact } = await (await request.get(base + "/" + id + "/snapshot")).json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "whiteboard") throw new Error("文件类型错误");
      return { revision: artifact.revision, elements: artifact.payload.data.elements };
    };
    try {
      await page.goto("/?doc=" + id);
      await expect(button(page, "脑图")).toBeEnabled();
      await use({ id, read });
    } finally { await deleteFixture(request, { artifactId: id, revision: 1 }); }
  },
});
async function root(page: Page, x = 232, y = 212) {
  await button(page, "脑图").click();
  await canvas(page).click({ position: { x, y } });
  await expect(editor(page)).toHaveValue("中心主题");
}
async function nameAndPress(page: Page, text: string, key = "Control+Enter") {
  const input = editor(page);
  await expect(input).toBeFocused();
  await input.fill(text);
  await input.press(key);
  if (key === "Control+Enter") await expect(input).toHaveCount(0);
  else await expect(input).toHaveValue("分支主题");
}

board("Tab and Enter create ordered topics and preserve IME, revisions, undo and escaped exports", async ({ page, request, board: { id, read } }) => {
  await root(page);
  await editor(page).dispatchEvent("compositionstart");
  await editor(page).press("Enter");
  await editor(page).dispatchEvent("compositionend");
  await expect(page.locator(".wb-topic")).toHaveCount(1);
  await nameAndPress(page, "春季上新", "Tab");
  await nameAndPress(page, "设计 <方案>", "Enter");
  await nameAndPress(page, "市场推广");
  await expect.poll(read).toMatchObject({ revision: 5, elements: [
    { typeId: "whiteboard.topic", attrs: { text: "春季上新" } },
    { attrs: { text: "设计 <方案>" } }, { attrs: { text: "市场推广" } },
  ] });
  const [a, b, c] = (await read()).elements;
  expect(a.children).toEqual([b.id, c.id]);
  checkedControl("白板","主工具栏","脑图");
  expect(b.transform.x).toBeGreaterThan(a.transform.x + a.transform.width);
  await node(page, "设计 <方案>").dblclick();
  await nameAndPress(page, "设计组", "Tab");
  await expect.poll(read).toMatchObject({ revision: 6, elements: [a, { attrs: { text: "设计组" } }, {}, { attrs: { text: "分支主题" } }] });
  await editor(page).press("Escape");
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 7, elements: [a, b, c] });
  const svg = await (await request.get(base + "/" + id + "/export/svg")).text();
  expect(svg).toContain("设计 &lt;方案&gt;");
  expect(svg.match(/class="wb-topic-edge"/g)).toHaveLength(2);
  await button(page, "重做").click();
  await expect.poll(read).toMatchObject({ revision: 8 });
  await page.reload();
  await expect(node(page, "设计组")).toBeVisible();
  await expect(page.locator(".wb-topic-edges path")).toHaveCount(3);
  await node(page, "设计组").click();
  await page.keyboard.press("Enter");
  await nameAndPress(page, "内容拍摄");
  await expect.poll(read).toMatchObject({ revision: 10 });
  const after = (await read()).elements;
  expect(after[0].children).toEqual([b.id, after[4].id, c.id]);
  expect(after[2].transform.y).toBeGreaterThan(after[4].transform.y);
  await node(page, "春季上新").click();
  await page.keyboard.press("Enter");
  await expect(editor(page)).toHaveValue("中心主题");
  await nameAndPress(page, "独立主题");
  await expect.poll(read).toMatchObject({ revision: 12 });
  await expect(page.locator(".wb-topic.is-root")).toHaveCount(2);
});

board("dragging, duplicating, deleting and restoring a branch keeps other roots intact", async ({ page, board: { read } }) => {
  await root(page);
  await nameAndPress(page, "第一棵", "Tab");
  await nameAndPress(page, "分支", "Tab");
  await nameAndPress(page, "叶子");
  await root(page, 910, 380);
  await nameAndPress(page, "独立树");
  await expect.poll(read).toMatchObject({ revision: 7 });
  const [a,b,c,other] = (await read()).elements;
  const box = (await node(page, "分支").boundingBox())!;
  const x = box.x + box.width / 2, y = box.y + box.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + 42, y + 112, { steps: 9 });
  await page.mouse.up();
  await expect.poll(read).toMatchObject({ revision: 8, elements: [a,
    { transform: { x: b.transform.x + 42, y: b.transform.y + 112 } },
    { transform: { x: c.transform.x + 42, y: c.transform.y + 112 } }, other] });
  const moved = (await read()).elements;
  await page.keyboard.press("Control+d");
  await expect.poll(read).toMatchObject({ revision: 9 });
  const copied = (await read()).elements;
  expect(copied).toHaveLength(6);
  expect(copied[4].children).toEqual([copied[5].id]);
  expect(copied[5].id).not.toBe(c.id);
  await page.keyboard.press("Delete");
  await expect.poll(read).toEqual({ revision: 10, elements: moved });
  await node(page, "分支").click();
  await page.keyboard.press("Delete");
  await expect.poll(read).toEqual({ revision: 11, elements: [{ ...a, children: [] }, other] });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 12, elements: moved });
  await expect(page.getByText("已同步 · revision 12", { exact: true })).toBeVisible();
  await expect(page.locator(".wb-topic")).toHaveCount(4);
  await page.keyboard.press("Control+a");
  await expect(page.locator(".wb-node.is-selected:has(.wb-topic)")).toHaveCount(4);
  await page.keyboard.press("Delete");
  await expect.poll(read).toEqual({ revision: 13, elements: [] });
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 14, elements: moved });
});

board("topic toolbar, lock, separate roots, clipboard, reader and history copies preserve branch structure", async ({ page, request, browser, board: { id, read } }, info) => {
  await page.setViewportSize({ width: 1280, height: 780 });
  const child = page.getByRole("button", { name: "子节点 Tab" });
  const sibling = page.getByRole("button", { name: "同级节点 Enter" });
  await root(page, 286, 235);
  await editor(page).fill("新品发布");
  await child.click();
  await expect(editor(page)).toHaveValue("分支主题");
  await editor(page).fill("产品设计");
  await sibling.click();
  await nameAndPress(page, "渠道预热", "Tab");
  await nameAndPress(page, "社交媒体", "Enter");
  await nameAndPress(page, "线下体验");
  await node(page, "产品设计").click();
  await page.keyboard.press("Tab");
  await nameAndPress(page, "包装打样", "Enter");
  await nameAndPress(page, "视觉规范");
  await root(page, 286, 562);
  await nameAndPress(page, "发布复盘", "Tab");
  await nameAndPress(page, "销售数据", "Enter");
  await nameAndPress(page, "用户反馈");
  await node(page, "销售数据").click();
  await button(page, "编辑文字").click();
  await nameAndPress(page, "渠道销量");
  await expect.poll(async () => (await read()).elements.at(-2)?.attrs.text).toBe("渠道销量");
  await expect(page.locator(".wb-topic.is-root")).toHaveCount(2);
  await expect(page.locator(".wb-topic-edges path")).toHaveCount(8);
  for (const name of ["子节点 Tab", "同级节点 Enter", "编辑文字"]) checkedControl("白板", "脑图节点属性", name);
  await node(page, "新品发布").click();
  await page.screenshot({ path: info.outputPath("topics.png") });
  await button(page, "锁定").click();
  await expect(child).toBeDisabled();
  await expect(sibling).toBeDisabled();
  await expect.poll(async () => (await read()).elements[0].attrs.locked).toBe(true);
  await button(page, "解锁").click();
  await expect.poll(async () => (await read()).elements[0].attrs.locked).toBe(false);
  const original = await read();
  const published = await request.post(base + "/" + id + "/revisions/" + original.revision + "/copy", { headers: { "x-transaction-id": crypto.randomUUID() } });
  expect(published.ok()).toBeTruthy();
  const copy = await published.json();
  try {
    const snapshot = await (await request.get(base + "/" + copy.id + "/snapshot")).json();
    expect(snapshot.artifact.payload.data.elements).toEqual(original.elements);
  } finally { await deleteFixture(request, { artifactId: copy.id, revision: 1 }); }
  if (hasTestIdentities) {
    expect((await request.put(base + "/" + id + "/collaborators/topic-reader", { data: { role: "viewer" } })).ok()).toBeTruthy();
    const reader = await browser.newPage(actorSession(actorHeaders("topic-reader")));
    try {
      await reader.goto("/?doc=" + id + "&shared=1");
      await expect(reader.getByRole("main", { name: "只读白板" })).toBeVisible();
      await expect(reader.locator(".wb-topic.is-root")).toHaveCount(2);
      await expect(reader.locator(".wb-topic-edges path")).toHaveCount(8);
      await expect(reader.locator(".wb-topic").filter({ hasText: "渠道销量" })).toBeVisible();
      await expect(button(reader, "脑图")).toHaveCount(0);
      await reader.keyboard.press("Enter");
      await expect(editor(reader)).toHaveCount(0);
    } finally { await reader.close(); }
  }
  await node(page, "产品设计").click();
  await page.keyboard.press("ControlOrMeta+x");
  await expect.poll(async () => (await read()).elements.length).toBe(7);
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(async () => (await read()).elements.length).toBe(10);
  const pasted = (await read()).elements.slice(-3);
  expect(pasted[0].children).toEqual([pasted[1].id, pasted[2].id]);
  expect(pasted.map(el => el.attrs.text)).toEqual(["产品设计", "包装打样", "视觉规范"]);
});

board("an offline rename and child insertion replay together after reload using the original transaction", async ({ page, context, board: { read } }) => {
  page.on("dialog", dialog => { void dialog.accept(); });
  await root(page);
  await expect.poll(read).toMatchObject({ revision: 2 });
  const before = await read();
  const attempts: string[] = [];
  let offline = true;
  await context.route("**/transactions", async route => {
    const body = route.request().postDataJSON();
    if (body.commands.some((c: {typeId: string}) => c.typeId === "whiteboard.insertTopic")) {
      attempts.push(body.transactionId);
      if (offline) return route.fulfill({ status: 503, json: { message: "模拟中断" } });
    }
    return route.continue();
  });
  await nameAndPress(page, "产品计划", "Tab");
  await editor(page).press("Escape");
  await expect(page.getByLabel("离线同步")).toContainText("保存在本机");
  expect(await read()).toEqual(before);
  const count = attempts.length;
  await page.reload();
  await expect(node(page, "产品计划")).toBeVisible();
  await expect(page.locator(".wb-topic-edges path")).toHaveCount(1);
  await expect.poll(() => attempts.length).toBeGreaterThan(count);
  offline = false;
  await expect.poll(read).toMatchObject({ revision: 3, elements: [{ attrs: { text: "产品计划" } }, { attrs: { text: "分支主题" } }] });
  expect(new Set(attempts).size).toBe(1);
  const [parent, child] = (await read()).elements;
  expect(parent.children).toEqual([child.id]);
});

board("the mind map template is one editable tree and Tab extends a selected branch", async ({ page, board: { read } }) => {
  await button(page, "浏览免费模板库 (M)").click();
  await page.getByRole("button", { name: /思维导图分支/ }).click();
  await expect.poll(read).toMatchObject({ revision: 2 });
  const inserted = (await read()).elements;
  const topics = inserted.filter(el => el.typeId === "whiteboard.topic");
  expect(topics).toHaveLength(5);
  expect(topics[0].children).toEqual(topics.slice(1).map(el => el.id));
  await expect(node(page, "年度产品规划")).toHaveClass(/is-selected/);
  await button(page, "撤销").click();
  await expect.poll(read).toEqual({ revision: 3, elements: [] });
  await button(page, "重做").click();
  await expect.poll(read).toEqual({ revision: 4, elements: inserted });
  await node(page, "功能规划").click();
  await page.keyboard.press("Tab");
  await nameAndPress(page, "编辑器优化");
  await expect.poll(async () => (await read()).elements.at(-1)?.attrs.text).toBe("编辑器优化");
  const result = await read();
  expect(result.revision).toBe(6);
  expect(result.elements.find(el => el.id === topics[2].id)?.children).toEqual([result.elements.at(-1)!.id]);
  await page.reload();
  await expect(page.locator(".wb-topic-edges path")).toHaveCount(5);
  await expect(node(page, "编辑器优化")).toBeVisible();
});

board("a locked descendant prevents partial cut, drag or deletion of the selected branch", async ({ page, board: { read } }) => {
  await page.setViewportSize({ width: 900, height: 640 });
  await root(page);
  await nameAndPress(page, "项目", "Tab");
  await nameAndPress(page, "受保护分支");
  await button(page, "锁定").click();
  await expect.poll(read).toMatchObject({ revision: 5, elements: [{}, { attrs: { locked: true } }] });
  const before = await read();
  const parent = node(page, "项目");
  await parent.click();
  await expect(button(page, "删除")).toBeDisabled();
  await parent.click({ button: "right" });
  await expect(page.getByRole("menuitem", { name: "剪切" })).toBeDisabled();
  await expect(page.getByRole("menuitem", { name: "删除" })).toBeDisabled();
  await page.keyboard.press("Escape");
  await parent.click();
  await page.keyboard.press("Control+x");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Delete");
  const box = (await parent.boundingBox())!;
  await page.mouse.move(box.x + 62, box.y + 24);
  await page.mouse.down();
  await page.mouse.move(box.x + 140, box.y + 92, { steps: 7 });
  await page.mouse.up();
  await node(page, "受保护分支").click();
  await button(page, "解锁").click();
  await expect.poll(read).toEqual({ revision: 6, elements: [before.elements[0], {
    ...before.elements[1], attrs: { text: "受保护分支", locked: false },
  }] });
});
