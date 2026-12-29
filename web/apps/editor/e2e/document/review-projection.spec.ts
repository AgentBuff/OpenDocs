import { expectUnderline } from "../support/formattedDocument.js";
import { expect, test as base, type APIRequestContext, type Page } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";
import type { DocumentReviewPage } from "@open-office/schema/api";
import { createDocumentFixture, deleteFixture, openDocument } from "../support/fixtures.js";

import { seedTable } from "./table-fixture.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
const endpoint = "http://127.0.0.1:8788/api/artifacts";
async function snapshot(request: APIRequestContext, id: string) {
  const response = await request.get(`${endpoint}/${id}/snapshot`);
  const result = (await response.json()) as SnapshotEnvelope;
  if (result.artifact.payload.kind !== "document") throw new Error("not a document");
  return { revision: result.artifact.revision, model: result.artifact.payload.data };
}
async function reviews(request: APIRequestContext, id: string): Promise<DocumentReviewPage> {
  return (await (await request.get(`${endpoint}/${id}/reviews`)).json()) as DocumentReviewPage;
}
async function transact(request: APIRequestContext, id: string, commands: DocumentCommand[]) {
  const { revision } = await snapshot(request, id);
  const transactionId = crypto.randomUUID();
  const response = await request.post(`${endpoint}/${id}/transactions`, {
    headers: { "if-match": `"${revision}"`, "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1,
      artifactId: id,
      baseRevision: revision,
      transactionId,
      intentId: crypto.randomUUID(),
      actorId: "cross-review",
      origin: "local",
      commands: commands.map((payload) => ({ commandId: crypto.randomUUID(), typeId: `document.${payload.type}`, payload })),
    },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
}
const test = base.extend<{ doc: Awaited<ReturnType<typeof setup>> }>({
  doc: async ({ page, request }, use) => {
    const file = await createDocumentFixture(request, "审阅预览");
    try {
      await use(await setup(page, request, file.artifactId));
    } finally {
      await deleteFixture(request, file);
    }
  },
});
// Only the fault-injection cases need exclusive routing. An activating
// offline worker can bypass page.route and turn the simulated outage into a
// real successful write. The ordinary and offline tests keep the worker.
const routedTest = test.extend({ serviceWorkers: "block" as const });
const mark = (...names: string[]) => names.forEach((name) => checkedControl("文档", "审阅 · 修订预览", name));
async function setup(page: Page, request: APIRequestContext, id: string) {
  const first = (await snapshot(request, id)).model.blocks[0];
  const blockId = first.id;
  await transact(request, id, [
    { type: "replaceBlockText", blockId, content: { text: "春🙂夏秋", runs: [] } },
    { type: "insertBlock", index: 1, block: { ...first, id: "last", content: { text: "冬天到了", runs: [] } } },
  ]);
  const before = await snapshot(request, id);
  const url = endpoint + "/" + id;
  expect((await request.put(url + "/collaborators/writer", { data: { role: "editor" } })).ok()).toBe(true);
  const suggest = async (
    threadId: string,
    start: number,
    end: number,
    originalText: string,
    replacement: string,
    last = 0,
  ) => {
    const ranges = [{ blockId, start, end }];
    if (last) ranges.push({ blockId: "last", start: 0, end: last });
    const result = await request.post(url + "/suggestions", {
      headers: { "x-oo-user": "writer" },
      data: {
        threadId: id + threadId,
        messageId: crypto.randomUUID(),
        body: "修改" + threadId,
        anchor: { version: 2, revision: before.revision, ranges },
        suggestion: { originalText, replacement },
      },
    });
    expect(result.status(), await result.text()).toBe(201);
  };
  await openDocument(page, id);
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "修订预览" });
  const button = (name: string) => dialog.getByRole("button", { name, exact: true });
  const open = async (name: string) => {
    await page.getByRole("button", { name: "标记选项", exact: true }).click();
    await page.getByRole("menuitem", { name, exact: true }).click();
    await expect(dialog.getByRole("article").first()).toBeVisible();
  };
  return {
    before,
    id,
    blockId,
    suggest,
    dialog,
    button,
    open,
    read: () => snapshot(request, id),
    threads: () => reviews(request, id),
  };
}

test("并排对照按正文顺序定位，预览跨段建议，拒绝不产生版本，接受只提交一次", async ({ page, doc }) => {
  const { dialog, button, open, suggest, before, read, threads } = doc;
  await suggest("tail", 2, 4, "夏秋\n冬天", "盛夏\n寒冬", 2);
  await suggest("first", 0, 2, "春🙂", "春日");
  await open("并排对照");
  const old = dialog.getByRole("article", { name: "原始正文" });
  const final = dialog.getByRole("article", { name: "最终正文" });
  await expect(old.locator("del")).toHaveText(["春🙂", "夏秋", "冬天"]);
  await expect(final.locator("ins")).toHaveText(["春日", "盛夏", "寒冬"]);
  await expect(dialog.getByText("writer")).toBeVisible();
  await expect(dialog).toContainText("修改first");
  checkedControl("文档", "审阅 · 标记选项", "并排对照");
  await button("下一处修订").click();
  await expect(dialog).toContainText("修改tail");
  await expect(final.locator("[data-current]")).toHaveCount(2);
  await button("上一处修订").click();
  await expect(dialog).toContainText("修改first");
  mark("上一处修订", "下一处修订");
  await button("原始状态").click();
  await expect(old).toContainText("春🙂夏秋");
  await expect(dialog.locator("ins,del")).toHaveCount(0);
  await button("最终状态").click();
  await expect(final).toContainText("春日盛夏");
  await expect(final).toContainText("寒冬到了");
  await expect(dialog.locator("ins,del")).toHaveCount(0);
  await button("显示标记").click();
  const marked = dialog.getByRole("article", { name: "带标记的正文" });
  await expect(marked.locator("ins")).toHaveText(["春日", "盛夏", "寒冬"]);
  await marked.locator("del").last().click();
  await expect(dialog).toContainText("修改tail");
  await button("并排对照").click();
  await expect(old).toBeVisible();
  await expect(final).toBeVisible();
  expect(await read()).toEqual(before);
  mark("原始状态", "最终状态", "显示标记", "并排对照");
  await button("上一处修订").click();
  await button("拒绝建议").click();
  await expect(final).toContainText("春🙂盛夏");
  await expect(dialog).toContainText("共 1 条建议");
  expect((await threads()).threads.find((t) => t.threadId === doc.id + "first")?.state).toBe("rejected");
  expect(await read()).toEqual(before);
  mark("拒绝建议");
  await button("接受建议").click();
  await expect(dialog).toContainText("暂无待处理的修订建议");
  await expect(old).toContainText("寒冬到了");
  const after = await read();
  expect(after.revision).toBe(before.revision + 1);
  expect(after.model.blocks.map((b) => b.content?.text)).toEqual(["春🙂盛夏", "寒冬到了"]);
  expect((await threads()).threads.find((t) => t.threadId === doc.id + "tail")?.state).toBe("accepted");
  mark("接受建议");
  await button("关闭预览").click();
  await expect(dialog).toHaveCount(0);
  await expect(page.locator(".block-row__content").first()).toBeEditable();
  mark("关闭预览");
});

test("原始状态与当前正文对齐，实时检测交叠建议，拒绝其中一条后恢复完整预览", async ({ doc, page }) => {
  const { dialog, button, open, suggest, read, before } = doc;
  await suggest("one", 1, 3, "🙂夏", "花");
  await open("原始状态");
  await expect(dialog.getByRole("article", { name: "原始正文" })).toContainText("春🙂夏秋");
  checkedControl("文档", "审阅 · 标记选项", "原始状态");
  await suggest("two", 2, 4, "夏秋\n冬天", "叶\n清晨", 2);
  await expect(dialog).toContainText("2 条建议未叠加");
  await button("并排对照").click();
  await expect(dialog).toContainText("建议范围重叠");
  await expect(dialog.locator("article ins,article del")).toHaveCount(0);
  await expect(dialog.getByRole("article", { name: "最终正文" })).toContainText("冬天到了");
  await button("拒绝建议").click();
  await expect(dialog.locator("article ins")).toHaveText(["叶", "清晨"]);
  await page.keyboard.press("Escape");
  await expect(dialog).toBeHidden();
  expect(await read()).toEqual(before);
});

test("窄屏修订模式可显式接受建议，普通快捷键不改写正文", async ({ page, doc }) => {
  await doc.suggest("one", 0, 2, "春🙂", "春天");
  await page.getByRole("button", { name: "修订模式", exact: true }).click();
  await doc.open("并排对照");
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(doc.button("接受建议")).toBeEnabled();
  await expect(doc.dialog.getByRole("article", { name: "最终正文" })).toContainText("春天夏秋");
  expect(await doc.dialog.evaluate((node) => node.scrollWidth <= node.clientWidth)).toBe(true);
  await page.keyboard.press("ControlOrMeta+z");
  await page.keyboard.press("Backspace");
  await expect(doc.dialog).toBeVisible();
  await expect(doc.button("关闭预览")).toBeInViewport();
  expect(await doc.read()).toEqual(doc.before);
  expect((await doc.threads()).threads[0].state).toBe("open");
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  await doc.button("关闭预览").click();
  await expect(body(page)).toHaveText("春天夏秋");
  await expect(body(page)).not.toBeEditable();
  expect((await doc.read()).revision).toBe(doc.before.revision + 1);
});

routedTest("读取失败时不把缓存建议当作最新结果，自动重试后再显示正文", async ({ page, doc }) => {
  await doc.suggest("one", 0, 2, "春🙂", "春天");
  await doc.open("并排对照");
  await expect(doc.dialog).toContainText("修改one");
  await doc.button("关闭预览").click();
  const url = "**/artifacts/" + doc.id + "/reviews";
  const failed = page.waitForResponse(res => res.url().endsWith("/" + doc.id + "/reviews") && res.status() === 500, { timeout: 15000 });
  await page.route(url, (route) => route.fulfill({ status: 500, json: { error: "busy" } }));
  await page.getByRole("button", { name: "标记选项", exact: true }).click();
  await page.getByRole("menuitem", { name: "并排对照", exact: true }).click();
  await failed;
  await expect(doc.dialog).toContainText("审阅记录加载失败");
  await expect(doc.dialog.getByRole("article")).toHaveCount(0);
  await expect(doc.button("接受建议")).toBeDisabled();
  await page.unroute(url);
  await expect(doc.dialog).toContainText("修改one");
  await expect(doc.button("接受建议")).toBeEnabled();
  expect(await doc.read()).toEqual(doc.before);
});

const reviewMode = (page: Page) => page.getByRole("button", { name: "修订模式", exact: true });
const reviewPanel = (page: Page) => page.getByRole("complementary", { name: "文档审阅" });
const directInput = (page: Page) => page.getByRole("textbox", { name: "直接输入修订" });
const body = (page: Page) => page.locator(".block-row__content").first();

async function startTyping(page: Page) {
  await reviewMode(page).click();
  await expect(reviewPanel(page)).toContainText("在正文中输入");
  await expect(body(page)).not.toBeEditable();
}
async function selectOriginal(page: Page, from: number, end: number, across = false) {
  await body(page).evaluate(
    (node, { from, end, across }) => {
      node.focus();
      const last = across ? document.querySelectorAll(".block-row__content")[1] : node;
      const locate = (root: Element, scalar: number): [Node, number] => {
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          const text = Array.from(walker.currentNode.textContent!);
          if (scalar <= text.length) return [walker.currentNode, text.slice(0, scalar).join("").length];
          scalar -= text.length;
        }
        throw new Error("选区超出原文");
      };
      window.getSelection()!.setBaseAndExtent(...locate(node, from), ...locate(last, end));
      document.dispatchEvent(new Event("selectionchange"));
    },
    { from, end, across },
  );
}

test("直接修订在正文光标连续输入，回车后预览并接受插入", async ({ page, doc }) => {
  await startTyping(page);
  await body(page).click({ position: { x: 2, y: 12 } });
  await expect(directInput(page)).toBeFocused();
  await page.keyboard.press("Home");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.type("New ");
  await page.keyboard.insertText("花🌱");
  await expect(directInput(page)).toHaveValue("New 花🌱");
  await expect(reviewPanel(page).getByRole("button", { name: "添加评论" })).toBeDisabled();
  await expect(reviewPanel(page).getByRole("button", { name: "提出建议" })).toBeDisabled();
  await expect(body(page)).toHaveText("春🙂夏秋");
  expect((await doc.threads()).threads).toHaveLength(0);
  await page.keyboard.press("Enter");
  await expect(reviewPanel(page).locator("li ins")).toHaveText("New 花🌱");
  expect((await doc.threads()).threads.map((t) => t.anchor?.ranges)).toEqual([[{ blockId: doc.blockId, start: 1, end: 1 }]]);
  expect(await doc.read()).toEqual(doc.before);
  await reviewMode(page).click();
  await doc.open("并排对照");
  await expect(doc.dialog.getByRole("article", { name: "最终正文" })).toContainText("春New 花🌱🙂夏秋");
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const after = await doc.read();
  expect(after.revision).toBe(doc.before.revision + 1);
  expect(after.model.blocks[0].content?.text).toBe("春New 花🌱🙂夏秋");
  checkedControl("文档", "审阅", "修订模式");
});
test("直接修订取消替换，重复退格删除，点击正文外仅提交一次", async ({ page, doc }) => {
  await startTyping(page);
  await selectOriginal(page, 1, 3);
  await page.keyboard.type("changed");
  await expect(directInput(page)).toHaveValue("changed");
  await expect(reviewPanel(page).getByPlaceholder("建议替换为…")).toHaveValue("changed");
  await page.keyboard.press("Escape");
  await expect(directInput(page)).toHaveCount(0);
  expect((await doc.threads()).threads).toHaveLength(0);
  await selectOriginal(page, 3, 3);
  await page.keyboard.press("Backspace");
  await page.keyboard.press("Backspace");
  await expect(page.locator(".direct-review del")).toHaveText("🙂夏");
  await reviewPanel(page).getByText("审阅", { exact: true }).click();
  await expect(reviewPanel(page).locator("li del")).toHaveText("🙂夏");
  expect((await doc.threads()).threads.map((t) => t.suggestion)).toEqual([{ originalText: "🙂夏", replacement: "" }]);
  expect(await doc.read()).toEqual(doc.before);
  await reviewMode(page).click();
  await reviewPanel(page).getByRole("button", { name: "接受", exact: true }).click();
  await expect(body(page)).toHaveText("春秋");
});
test("直接修订跨段粘贴保留段落边界，拒绝后无正文变化", async ({ page, doc }) => {
  await startTyping(page);
  await selectOriginal(page, 2, 2, true);
  await body(page).evaluate((node) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", "晚春\r\n初夏");
    node.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData }));
  });
  await expect(directInput(page)).toHaveValue("晚春\n初夏");
  await page.keyboard.press("Enter");
  await expect(reviewPanel(page).locator("li ins")).toHaveText("晚春 初夏");
  const [thread] = (await doc.threads()).threads;
  expect(thread.suggestion).toEqual({ originalText: "夏秋\n冬天", replacement: "晚春\n初夏" });
  await reviewPanel(page).getByRole("button", { name: "拒绝", exact: true }).click();
  await expect(reviewPanel(page)).toContainText("已拒绝");
  expect(await doc.read()).toEqual(doc.before);
});
test("直接修订不覆盖手工批注草稿", async ({ page, doc }) => {
  await startTyping(page);
  const draft = reviewPanel(page).getByPlaceholder("评论内容，可使用 @用户ID");
  await draft.fill("保留我的批注");
  await selectOriginal(page, 1, 2);
  await page.keyboard.press("Delete");
  await expect(reviewPanel(page)).toContainText("请先处理");
  await expect(draft).toHaveValue("保留我的批注");
  await expect(directInput(page)).toHaveCount(0);
  expect((await doc.threads()).threads).toHaveLength(0);
  expect(await doc.read()).toEqual(doc.before);
});

async function dragSelection(page: Page, start: number, end: number) {
  const points = await body(page).evaluate(
    (node, { start, end }) => {
      const text = document.createTreeWalker(node, NodeFilter.SHOW_TEXT).nextNode()!;
      const point = (scalar: number) => {
        const r = document.createRange();
        r.setStart(text, Array.from(text.textContent!).slice(0, scalar).join("").length);
        r.collapse(true);
        const box = r.getBoundingClientRect();
        return { x: box.x + 1, y: box.y + box.height / 2 };
      };
      return [point(start), point(end)];
    },
    { start, end },
  );
  await page.mouse.move(points[0].x, points[0].y);
  await page.mouse.down();
  await page.mouse.move(points[1].x, points[1].y, { steps: 6 });
  await page.mouse.up();
  await expect(directInput(page)).toBeFocused();
}
test("直接修订拖选后取消中文输入不删除，确认候选只形成一条替换", async ({ page, doc }) => {
  await startTyping(page);
  const ime = await page.context().newCDPSession(page);
  const compose = (text: string) =>
    ime.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
  await dragSelection(page, 1, 3);
  await compose("xia");
  await expect(directInput(page)).toHaveValue("xia");
  await expect(reviewPanel(page).getByPlaceholder("建议替换为…")).toHaveValue("");
  await compose("");
  await expect(directInput(page)).toHaveValue("");
  await page.keyboard.press("Enter");
  await expect(directInput(page)).toHaveCount(0);
  await expect(reviewPanel(page).getByPlaceholder("评论内容，可使用 @用户ID")).toHaveValue("");
  expect((await doc.threads()).threads).toHaveLength(0);
  await dragSelection(page, 1, 3);
  await compose("sheng");
  await compose("shengxia");
  await ime.send("Input.insertText", { text: "盛夏" });
  await expect(directInput(page)).toHaveValue("盛夏");
  await expect(reviewPanel(page).getByPlaceholder("建议替换为…")).toHaveValue("盛夏");
  await page.keyboard.press("Enter");
  await expect(reviewPanel(page).locator("li ins")).toHaveText("盛夏");
  expect((await doc.threads()).threads.map((t) => t.suggestion)).toEqual([{ originalText: "🙂夏", replacement: "盛夏" }]);
  expect(await doc.read()).toEqual(doc.before);
});
test("直接修订单元格用行列标识定位，接受后只改目标格", async ({ page, doc, request }) => {
  await seedTable(request, doc.id);
  await page.reload();
  const cell = page.locator('[data-table-cell-id="r1-b"]');
  await expect(cell).toHaveText("abcd");
  const before = await doc.read();
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await cell.click();
  await expect(directInput(page)).toBeFocused();
  await page.keyboard.press("End");
  await page.keyboard.press("Backspace");
  await page.keyboard.type("Z");
  await page.keyboard.press("Enter");
  await expect(reviewPanel(page).locator("li ins")).toHaveText("Z");
  await expect(cell.locator("[data-review-added]")).toHaveAttribute("data-review-added", "Z");
  await expect(cell.locator("[data-review-removed]")).toHaveText("d");
  await expect(cell).toHaveText("abcd");
  expect((await doc.threads()).threads[0].anchor?.ranges).toEqual([
    { blockId: "table", rowId: "r1", cellId: "r1-b", start: 3, end: 4 },
  ]);
  expect(await doc.read()).toEqual(before);
  await reviewMode(page).click();
  await reviewPanel(page).getByRole("button", { name: "接受", exact: true }).click();
  await expect(cell).toHaveText("abcZ");
  await expect(page.locator('[data-table-cell-id="r1-a"]')).toHaveText("abcd");
  expect((await doc.read()).revision).toBe(before.revision + 1);
});
routedTest("直接修订发送响应丢失后重试保留同一条建议", async ({ page, doc }) => {
  await startTyping(page);
  const posted: string[] = [];
  await page.route("**/artifacts/" + doc.id + "/suggestions", async (route) => {
    posted.push(route.request().postDataJSON().threadId);
    if (posted.length > 1) return route.continue();
    const response = await route.fetch();
    expect(response.status()).toBe(201);
    await route.abort("failed");
  });
  await selectOriginal(page, 0, 1);
  await page.keyboard.type("SPRING");
  await page.keyboard.press("Enter");
  await expect(reviewPanel(page)).toContainText("批注发送失败");
  await reviewPanel(page).getByRole("button", { name: "重试发送批注" }).click();
  await expect(reviewPanel(page).getByRole("button", { name: "重试发送批注" })).toHaveCount(0);
  expect(posted).toEqual([posted[0], posted[0]]);
  expect((await doc.threads()).threads.map((t) => t.suggestion)).toEqual([{ originalText: "春", replacement: "SPRING" }]);
  expect(await doc.read()).toEqual(doc.before);
});

test("直接修订窄屏取消和提交按钮，文字相同禁用提交", async ({ page, doc }) => {
  await startTyping(page);
  await dragSelection(page, 0, 1);
  await page.keyboard.insertText("春");
  const direct = page.getByRole("group", { name: "正文修订" });
  const submit = direct.getByRole("button", { name: "提交修订" });
  const cancel = direct.getByRole("button", { name: "取消修订" });
  await expect(submit).toBeDisabled();
  checkedGuard("文档", "审阅 · 正文修订", "提交修订");
  await directInput(page).fill("初春");
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(cancel).toBeInViewport();
  await cancel.click();
  await expect(direct).toHaveCount(0);
  await expect(reviewPanel(page).getByLabel("建议替换为")).toHaveValue("");
  expect((await doc.threads()).threads).toHaveLength(0);
  checkedControl("文档", "审阅 · 正文修订", "取消修订");
  await page.setViewportSize({ width: 1440, height: 960 });
  await dragSelection(page, 0, 1);
  await page.keyboard.insertText("早春");
  await expect(directInput(page)).toHaveValue("早春");
  await expect(submit).toBeEnabled();
  await submit.click();
  await expect(reviewPanel(page).locator("li ins")).toHaveText("早春");
  expect((await doc.threads()).threads.map((t) => t.suggestion)).toEqual([{ originalText: "春", replacement: "早春" }]);
  expect(await doc.read()).toEqual(doc.before);
  checkedControl("文档", "审阅 · 正文修订", "直接输入修订");
  checkedControl("文档", "审阅 · 正文修订", "提交修订");
});

test("直接修订保留手动批注入口，选区与消息不写入正文", async ({ page, doc }) => {
  await startTyping(page);
  const panel = reviewPanel(page);
  await selectOriginal(page, 1, 3);
  await panel.getByRole("button", { name: "使用当前选区" }).click();
  await expect(panel).toContainText("🙂夏");
  for (const name of ["添加评论", "提出建议"]) {
    await expect(panel.getByRole("button", { name })).toBeDisabled();
    checkedGuard("文档", "审阅 · 批注与建议", name);
  }
  await panel.getByLabel("评论内容").fill("手工批注");
  await panel.getByRole("button", { name: "添加评论" }).click();
  await expect(panel.locator("li")).toContainText("手工批注");
  const [thread] = (await doc.threads()).threads;
  expect(thread.kind).toBe("comment");
  expect(thread.quotedText).toBe("🙂夏");
  checkedControl("文档", "审阅 · 批注与建议", "添加评论");
  await panel.getByRole("button", { name: "关闭", exact: true }).click();
  await expect(panel).toBeHidden();
  checkedControl("文档", "审阅 · 批注与建议", "关闭");
  await selectOriginal(page, 0, 1);
  await page.keyboard.press("Delete");
  await page.keyboard.press("Enter");
  await expect(panel.locator("li del")).toHaveText("春");
  expect(await doc.read()).toEqual(doc.before);
});

test("直接修订用键盘扩选和撤销，避免空内容误删原文", async ({ page, doc }) => {
  await startTyping(page);
  const atStart = async () => {
    await body(page).click({ position: { x: 2, y: 12 } });
    await expect(directInput(page)).toBeFocused();
    await page.keyboard.press("Home");
  };
  await atStart();
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Shift+ArrowRight");
  await page.keyboard.press("Shift+ArrowRight");
  await page.keyboard.press("Shift+ArrowLeft");
  await page.keyboard.insertText("花");
  await expect(page.locator(".direct-review del")).toHaveText("🙂");
  await page.keyboard.press("ControlOrMeta+z");
  await expect(directInput(page)).toHaveValue("");
  await page.keyboard.press("Enter");
  await expect(directInput(page)).toHaveCount(0);
  expect((await doc.threads()).threads).toHaveLength(0);
  await atStart();
  await page.keyboard.press("Delete");
  await expect(page.locator(".direct-review del")).toHaveText("春");
  await page.keyboard.press("ControlOrMeta+z");
  await expect(directInput(page)).toHaveCount(0);
  await expect(reviewPanel(page).getByLabel("评论内容")).toHaveValue("");
  expect(await doc.read()).toEqual(doc.before);
});

test("直接修订遇协作者改写原文保留草稿，重新确认前不发送", async ({ page, doc, request }) => {
  await startTyping(page);
  await dragSelection(page, 1, 3);
  await page.keyboard.insertText("盛夏");
  await transact(request, doc.id, [
    { type: "replaceBlockText", blockId: doc.blockId, content: { text: "春末夏秋", runs: [] } },
  ]);
  await expect(body(page)).toHaveText("春末夏秋");
  await page.keyboard.press("Enter");
  const panel = reviewPanel(page);
  await expect(panel).toContainText("引用内容已变化");
  await expect(panel.getByLabel("建议替换为")).toHaveValue("盛夏");
  await expect(panel.getByRole("button", { name: "提出建议" })).toBeDisabled();
  expect((await doc.threads()).threads).toHaveLength(0);
  await selectOriginal(page, 1, 3);
  await panel.getByRole("button", { name: "使用当前选区" }).click();
  await expect(panel).toContainText("末夏");
  await panel.getByRole("button", { name: "提出建议" }).click();
  await expect(panel.locator("li ins")).toHaveText("盛夏");
  expect((await doc.threads()).threads.map((t) => t.suggestion)).toEqual([{ originalText: "末夏", replacement: "盛夏" }]);
  expect((await doc.read()).revision).toBe(doc.before.revision + 1);
});

test("直接修订换行保留在一个段落中，快捷键指南列出提交和取消", async ({ page, doc }) => {
  await page.keyboard.press("ControlOrMeta+/");
  const shortcuts = page.getByRole("dialog", { name: "快捷键与 Markdown 指南" });
  await expect(shortcuts).toContainText("修订模式中提交 / 取消当前文字建议");
  await expect(shortcuts).toContainText("在修订输入框中换行");
  await page.keyboard.press("Escape");
  await startTyping(page);
  await dragSelection(page, 0, 2);
  await page.keyboard.insertText("春");
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.insertText("初夏");
  await expect(directInput(page)).toHaveValue("春\n初夏");
  expect((await doc.threads()).threads).toHaveLength(0);
  await page.keyboard.press("Enter");
  await expect(reviewPanel(page).locator("li ins")).toHaveText("春 初夏");
  await reviewMode(page).click();
  await reviewPanel(page).getByRole("button", { name: "接受", exact: true }).click();
  await expect.poll(async () => (await doc.read()).model.blocks[0].content?.text).toBe("春\n初夏夏秋");
  const after = await doc.read();
  expect(after.model.root).toEqual(doc.before.model.root);
  expect(after.revision).toBe(doc.before.revision + 1);
});

routedTest("直接修订发送失败并重开后从草稿重试，保留原引用和建议编号", async ({ page, doc }) => {
  await startTyping(page);
  const posted: string[] = [];
  let online = false;
  const failed = page.waitForResponse(res => res.url().endsWith("/" + doc.id + "/suggestions") && res.status() === 503, { timeout: 15000 });
  await page.route("**/artifacts/" + doc.id + "/suggestions", (route) => {
    posted.push(route.request().postDataJSON().threadId);
    return online ? route.continue() : route.fulfill({ status: 503, json: { error: "retry" } });
  });
  await dragSelection(page, 1, 3);
  await page.keyboard.insertText("盛夏");
  await page.keyboard.press("Enter");
  const panel = reviewPanel(page);
  await failed;
  expect(posted[0]).toBeTruthy();
  await expect(panel).toContainText("批注发送失败");
  await page.reload();
  await expect(panel.getByLabel("建议替换为")).toHaveValue("盛夏");
  await expect(panel).toContainText("🙂夏");
  expect((await doc.threads()).threads).toHaveLength(0);
  online = true;
  await page.evaluate(() => window.dispatchEvent(new Event("online")));
  await expect(panel.locator("li ins")).toHaveText("盛夏");
  expect(posted.length).toBeGreaterThan(1);
  expect(new Set(posted).size).toBe(1);
  expect((await doc.threads()).threads.map((t) => t.threadId)).toEqual([posted[0]]);
  expect(await doc.read()).toEqual(doc.before);
});
const formatButton = (page: Page, label: string) =>
  reviewPanel(page)
    .getByRole("group", { name: "格式修订" })
    .getByRole("button", { name: "建议" + label });

test("格式修订拖选含表情的正文，叠加加粗和斜体，逐条接受不改文字", async ({ page, doc }) => {
  await startTyping(page);
  await body(page).click({ position: { x: 2, y: 12 } });
  await expect(directInput(page)).toBeFocused();
  for (const label of ["加粗", "斜体", "下划线", "删除线"]) {
    await expect(formatButton(page, label)).toBeDisabled();
    checkedGuard("文档", "审阅 · 格式修订", "建议" + label);
  }
  await page.keyboard.press("Escape");
  await dragSelection(page, 0, 2);
  for (const label of ["加粗", "斜体"]) {
    await formatButton(page, label).click();
    await expect(reviewPanel(page).locator("li")).toContainText(["格式修订 · " + label]);
  }
  expect(await doc.read()).toEqual(doc.before);
  expect((await doc.threads()).threads.map((t) => t.suggestion?.format)).toEqual(
    expect.arrayContaining([
      { attribute: "bold", enabled: true, original: "00" },
      { attribute: "italic", enabled: true, original: "00" },
    ]),
  );
  await reviewMode(page).click();
  await doc.open("并排对照");
  const old = doc.dialog.getByRole("article", { name: "原始正文" });
  const final = doc.dialog.getByRole("article", { name: "最终正文" });
  await expect(old.locator("[data-review-format]")).toHaveText("春🙂");
  await expect(old.locator("strong,em")).toHaveCount(0);
  await expect(final.locator("em strong")).toHaveText("春🙂");
  await expect(final.locator("ins,del")).toHaveCount(0);
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("共 1 条建议");
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const after = await doc.read();
  expect(after.revision).toBe(doc.before.revision + 2);
  expect(after.model.blocks[0].content).toMatchObject({
    text: "春🙂夏秋",
    runs: [
      { start: 0, end: 2, style: { bold: true, italic: true } },
      { start: 2, end: 4, style: { bold: false, italic: false } },
    ],
  });
  for (const name of ["建议加粗", "建议斜体"]) checkedControl("文档", "审阅 · 格式修订", name);
});
test("格式修订跨段建议下划线，拒绝不写入正文", async ({ page, doc }) => {
  await startTyping(page);
  await selectOriginal(page, 1, 3, true);
  await formatButton(page, "下划线").click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 下划线");
  await reviewMode(page).click();
  await doc.open("原始状态");
  await doc.button("显示标记").click();
  await expect(doc.dialog.locator("[data-review-format] u")).toHaveText(["🙂夏秋", "冬天到"]);
  await doc.button("拒绝建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  expect(await doc.read()).toEqual(doc.before);
  expect((await doc.threads()).threads[0].state).toBe("rejected");
  checkedControl("文档", "审阅 · 格式修订", "建议下划线");
});
test("格式修订单元格键盘扩选，接受删除线只影响选中文字", async ({ page, doc, request }) => {
  await seedTable(request, doc.id);
  await page.reload();
  const cell = page.locator('[data-table-cell-id="r1-b"]');
  await expect(cell).toHaveText("abcd");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await cell.click();
  await expect(directInput(page)).toBeFocused();
  await page.keyboard.press("End");
  await page.keyboard.press("Shift+ArrowLeft");
  await formatButton(page, "删除线").click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 删除线");
  await expect(cell.locator('[data-inline-format="strikethrough"]')).toHaveText("d");
  expect((await doc.threads()).threads[0].anchor?.ranges).toEqual([
    { blockId: "table", rowId: "r1", cellId: "r1-b", start: 3, end: 4 },
  ]);
  await reviewMode(page).click();
  await reviewPanel(page).getByRole("button", { name: "接受", exact: true }).click();
  await expect(cell.locator("s")).toHaveText("d");
  await expect(cell).toHaveText("abcd");
  await expect(page.locator('[data-table-cell-id="r1-a"] s')).toHaveCount(0);
  checkedControl("文档", "审阅 · 格式修订", "建议删除线");
});
test("格式修订遇到协作者改变同一属性时拒绝旧建议，其他格式保留", async ({ page, doc, request }) => {
  await startTyping(page);
  await selectOriginal(page, 0, 2);
  await formatButton(page, "加粗").click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 加粗");
  const [thread] = (await doc.threads()).threads;
  const url = endpoint + "/" + doc.id;
  const propose = async (original: string, replacement = "春🙂") =>
    request.post(url + "/suggestions", {
      data: {
        threadId: crypto.randomUUID(),
        messageId: crypto.randomUUID(),
        anchor: thread.anchor,
        body: "格式",
        suggestion: { originalText: "春🙂", replacement, format: { attribute: "bold", enabled: true, original } },
      },
    });
  expect((await propose("00", "改写")).status()).toBe(400);
  expect((await propose("11")).status()).toBe(400);
  expect((await propose("10")).status()).toBe(409);
  await transact(request, doc.id, [
    { type: "patchInlineRange", blockId: doc.blockId, range: { start: 1, end: 2 }, patch: { bold: true, italic: true } },
  ]);
  const changed = await doc.read();
  expect((await doc.threads()).threads).toMatchObject([{ anchorState: "stale", state: "open" }]);
  const response = await request.patch(url + "/reviews/" + thread.threadId, {
    data: { state: "accepted", expectedStateVersion: thread.stateVersion },
  });
  expect(response.status()).toBe(409);
  await expect(reviewPanel(page)).toContainText("引用文字或格式已变化");
  await reviewMode(page).click();
  await expect(reviewPanel(page).getByRole("button", { name: "接受", exact: true })).toBeDisabled();
  expect(await doc.read()).toEqual(changed);
});

test("格式修订可以取消已有加粗，同时保持斜体和未选中的文字", async ({ page, doc, request }) => {
  await transact(request, doc.id, [
    { type: "patchInlineRange", blockId: doc.blockId, range: { start: 0, end: 4 }, patch: { bold: true, italic: true } },
  ]);
  await page.reload();
  await expect(body(page).locator("em strong")).toHaveText("春🙂夏秋");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await selectOriginal(page, 1, 3);
  const button = formatButton(page, "加粗");
  await expect(button).toHaveAttribute("aria-pressed", "true");
  await button.click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 取消加粗");
  await reviewMode(page).click();
  await doc.open("并排对照");
  const final = doc.dialog.getByRole("article", { name: "最终正文" });
  await expect(final.locator("em strong")).toHaveText(["春", "秋"]);
  await expect(final.locator("[data-review-format] em")).toHaveText("🙂夏");
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  expect(
    (await doc.read()).model.blocks[0].content?.runs.map((run) => [run.start, run.end, run.style.bold, run.style.italic]),
  ).toEqual([
    [0, 1, true, true],
    [1, 3, false, true],
    [3, 4, true, true],
  ]);
});
test("格式修订从开始工具栏提交四种格式，正文不发生即时更改", async ({ page, doc }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await dragSelection(page, 0, 2);
  for (const label of ["加粗", "斜体", "下划线", "删除线"]) {
    const button = page.getByRole("button", { name: label, exact: true });
    await button.click();
    await expect(reviewPanel(page)).toContainText("格式修订 · " + label);
  }
  expect((await doc.threads()).threads.map((t) => t.suggestion?.format?.attribute).sort()).toEqual([
    "bold",
    "italic",
    "strikethrough",
    "underline",
  ]);
  expect(await doc.read()).toEqual(doc.before);
  await reviewPanel(page).getByLabel("评论内容").fill("待发评论");
  await expect(page.getByRole("button", { name: "加粗", exact: true })).toBeDisabled();
});
test("格式修订在文字选区使用快捷键，未确认的替换草稿不触发格式建议", async ({ page, doc }) => {
  await startTyping(page);
  await dragSelection(page, 1, 3);
  for (const [key, label] of [
    ["Control+b", "加粗"],
    ["Meta+i", "斜体"],
    ["Control+u", "下划线"],
  ]) {
    await expect(formatButton(page, label)).toBeEnabled();
    await page.keyboard.press(key);
    await expect(reviewPanel(page)).toContainText("格式修订 · " + label);
  }
  await page.keyboard.insertText("保留");
  await expect(directInput(page)).toHaveValue("保留");
  await page.keyboard.press("Control+b");
  await expect(directInput(page)).toHaveValue("保留");
  await page.keyboard.press("Escape");
  expect((await doc.threads()).threads).toHaveLength(3);
  expect(await doc.read()).toEqual(doc.before);
});
const inlineButton = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
async function selectSize(page: Page, name: string) {
  await page.getByRole("combobox", { name: "字号", exact: true }).click();
  await page.getByRole("listbox", { name: "字号", exact: true }).getByRole("option", { name, exact: true }).click();
}
async function compareFormats(page: Page, doc: Awaited<ReturnType<typeof setup>>) {
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await reviewMode(page).click();
  await doc.open("并排对照");
  return doc.dialog.getByRole("article", { name: "最终正文" });
}
for (const mode of ["专业", "简约"] as const) {
  test("数值修订" + mode + "工具栏的字号、字体、前景色、底纹与高亮可独立预览和接受", async ({ page, doc }) => {
    test.setTimeout(55000);
    await startTyping(page);
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    const switchTo = async (name: string) => {
      await inlineButton(page, "工具栏切换").click();
      await page.getByRole("menuitem", { name: name + "工具栏", exact: true }).click();
    };
    if (mode === "简约") await switchTo(mode);
    await dragSelection(page, 1, 3);
    await selectSize(page, "小一");
    await expect(reviewPanel(page).locator("li")).toContainText(["字号改为 24 磅"]);
    await page.getByRole("combobox", { name: "字体", exact: true }).click();
    await page.getByRole("textbox", { name: "搜索字体" }).fill("思源宋体");
    await page.getByRole("option", { name: "思源宋体", exact: true }).click();
    await expect(reviewPanel(page).locator("li")).toContainText(["字体改为"]);
    for (const [name, color] of [
      ["字体颜色", "#234567"],
      ["文字高亮", "#fff1c6"],
      ["底纹颜色", "#abcdef"],
    ]) {
      await inlineButton(page, name === "文字高亮" && mode === "专业" ? "高亮文本更多选项" : name + "更多选项").click();
      const menu=page.getByRole("menu",{name:name+"选择"});
      if(name==="文字高亮")await menu.getByRole("menuitem",{name:"扩展色板"}).click();
      await menu.getByRole("menuitem",{name:"更多颜色"}).click();
      await menu.getByLabel("Hex",{exact:true}).fill(color);
      await menu.getByRole("button",{name:"应用"}).click();
      await expect(reviewPanel(page).locator("li")).toContainText([new RegExp(name + "改为 " + color, "i")]);
    }
    if (mode === "简约") await switchTo("专业");
    expect(await doc.read()).toEqual(doc.before);
    expect((await doc.threads()).threads.map((t) => t.suggestion?.format?.attribute).sort()).toEqual([
      "color",
      "fontFamily",
      "fontSize",
      "highlight",
      "shading",
    ]);
    const final = await compareFormats(page, doc);
    const mark = final.locator("[data-review-format]");
    await expect(mark).toHaveText("🙂夏");
    await expect(mark.locator("[data-run-start]")).toHaveCSS("font-size", "32px");
    await expect(mark.locator("[data-run-start]")).toHaveCSS("color", "rgb(35, 69, 103)");
    await expect(mark.locator("[data-run-start]")).toHaveCSS("background-color", "rgb(255, 241, 198)");
    await expect(mark.locator("[data-shading]")).toHaveCSS("background-color", "rgb(171, 205, 239)");
    for (let remaining = 4; remaining >= 0; remaining--) {
      await doc.button("接受建议").click();
      await expect(doc.dialog).toContainText(remaining ? "共 " + remaining + " 条建议" : "暂无待处理的修订建议");
    }
    const after = await doc.read();
    expect(after.revision).toBe(doc.before.revision + 5);
    expect(after.model.blocks[0].content).toMatchObject({
      text: "春🙂夏秋",
      runs: [
        { start: 0, end: 1, style: { fontSize: null, color: null } },
        {
          start: 1,
          end: 3,
          style: {
            fontFamily: expect.stringMatching(/Noto Serif SC/),
            fontSize: 24,
            color: expect.stringMatching(/^#234567$/i),
            shading: expect.stringMatching(/^#abcdef$/i),
            highlight: expect.stringMatching(/^#fff1c6$/i),
          },
        },
        { start: 3, end: 4, style: { fontSize: null, color: null } },
      ],
    });
    for (const label of [
      "字体",
      "字号",
      "字体颜色更多选项",
      mode === "专业" ? "高亮文本更多选项" : "文字高亮更多选项",
      "底纹颜色更多选项",
    ]) {
      checkedControl("文档", mode === "专业" ? "开始" : "简约", label);
    }
  });
}
test("数值修订字符间距、缩放与上标可叠加，拒绝后版本不变", async ({ page, doc }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await dragSelection(page, 0, 2);
  for (const [name, value] of [
    ["字符间距", "1.5"],
    ["字符缩放", "125"],
  ]) {
    await inlineButton(page, name).click();
    const popup = page.getByRole("dialog", { name });
    await popup.getByRole("slider").fill(value);
    await popup.getByRole("button", { name: "应用", exact: true }).click();
    await expect(reviewPanel(page)).toContainText(name + "改为 " + (name === "字符间距" ? "加宽 1.5 磅" : value));
  }
  await inlineButton(page, "上标下标").click();
  await page.getByRole("menuitem", { name: /上标/ }).click();
  await expect(reviewPanel(page).locator("li")).toContainText(["格式修订 · 上标"]);
  const final = await compareFormats(page, doc);
  const run = final.locator("[data-review-format] [data-run-start]");
  await expect(run).toHaveCSS("letter-spacing", "2px");
  await expect(final.locator('[data-review-format] [data-char-scale="125"]')).toHaveText("春🙂");
  await expect(run).toHaveCSS("vertical-align", "super");
  for (const label of ["字符间距", "字符缩放", "上标下标"]) checkedControl("文档", "开始", label);
  for (let i = 2; i >= 0; i--) {
    await doc.button("拒绝建议").click();
    await expect(doc.dialog).toContainText(i ? "共 " + i + " 条建议" : "暂无待处理的修订建议");
  }
  expect(await doc.read()).toEqual(doc.before);
});
test("数值修订混合字号逐段增大，保留原始字体和前景色", async ({ page, doc, request }) => {
  await transact(request, doc.id, [
    {
      type: "patchInlineRange",
      blockId: doc.blockId,
      range: { start: 0, end: 2 },
      patch: { fontSize: 10.5, color: "#cc0000" },
    },
    {
      type: "patchInlineRange",
      blockId: doc.blockId,
      range: { start: 2, end: 3 },
      patch: { fontSize: 512, fontFamily: "serif" },
    },
  ]);
  await page.reload();
  await expect(body(page).locator("[data-run-start]")).toHaveCount(3);
  const before = await doc.read();
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await body(page).evaluate((node) => {
    const range = document.createRange();
    range.selectNodeContents(node);
    window.getSelection()!.removeAllRanges();
    window.getSelection()!.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  });
  await inlineButton(page, "增大字号").click();
  await expect(reviewPanel(page).locator("li")).toContainText(["格式修订 · 增大字号"]);
  expect((await doc.threads()).threads[0].suggestion?.format).toEqual({
    attribute: "fontSizeStep",
    value: 1,
    original: [
      { count: 2, value: 10.5 },
      { count: 1, value: 512 },
      { count: 1, value: null },
    ],
  });
  expect(await doc.read()).toEqual(before);
  const final = await compareFormats(page, doc);
  const runs = final.locator("[data-review-format] [data-run-start]");
  for (const [i, size] of [11.5, 512, 12].entries()) {
    await expect.poll(() => runs.nth(i).evaluate(el => parseFloat(getComputedStyle(el).fontSize))).toBeCloseTo(size * 4 / 3, 2);
  }
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const after = await doc.read();
  expect(after.revision).toBe(before.revision + 1);
  checkedControl("文档", "开始", "增大字号");
  expect(after.model.blocks[0].content?.runs).toMatchObject([
    { start: 0, end: 2, style: { fontSize: 11.5, color: "#cc0000" } },
    { start: 2, end: 3, style: { fontSize: 512, fontFamily: "serif" } },
    { start: 3, end: 4, style: { fontSize: 12 } },
  ]);
});
test("数值修订恢复默认字号和清除高亮，保留底纹，重复操作不会发送空建议", async ({ page, doc, request }) => {
  await transact(request, doc.id, [
    {
      type: "patchInlineRange",
      blockId: doc.blockId,
      range: { start: 0, end: 4 },
      patch: { fontSize: 24, highlight: "#abc", shading: "#def" },
    },
  ]);
  await page.reload();
  await expect(body(page).locator("[data-shading]")).toHaveText("春🙂夏秋");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await dragSelection(page, 0, 2);
  await expect(page.getByRole("combobox", { name: "字号", exact: true })).toContainText("小一");
  await selectSize(page, "小一");
  expect((await doc.threads()).threads).toHaveLength(0);
  await selectSize(page, "默认字号");
  await expect(reviewPanel(page).locator("li")).toContainText(["恢复默认字号"]);
  await inlineButton(page, "文字高亮").click();
  await expect(reviewPanel(page).locator("li")).toContainText(["清除文字高亮"]);
  await compareFormats(page, doc);
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("共 1 条建议");
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const content = (await doc.read()).model.blocks[0].content!;
  expect(content.runs[0].style.fontSize ?? null).toBeNull();
  expect(content.runs[0].style.highlight ?? null).toBeNull();
  expect(content.runs[0].style.shading).toBe("#def");
  checkedControl("文档", "开始", "文字高亮");
  expect(content.runs[1]).toMatchObject({ start: 2, end: 4, style: { fontSize: 24, highlight: "#abc", shading: "#def" } });
});
for (const [label, css] of [
  ["单实线 ───────", "solid"],
  ["双下划线 ═══════", "double"],
  ["粗实线 ━━━━━━━", "thick"],
  ["点线 ·········", "dotted"],
  ["虚线 - - - - -", "dashed"],
  ["点划线 ─·─·─·─", "dotDash"],
  ["双点划线 ─··─··─", "dotDotDash"],
  ["波浪线 ～～～～", "wavy"],
] as const) {
  test("样式修订通过下划线菜单建议" + label + "并在接受后重新加载", async ({ page, doc }) => {
    await startTyping(page);
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    await dragSelection(page, 1, 3);
    await inlineButton(page, "下划线更多选项").click();
    await page.getByRole("menuitem", { name: label, exact: true }).click();
    await expect(reviewPanel(page).locator("li")).toContainText(["下划线改为" + label.split(" ")[0]]);
    expect(await doc.read()).toEqual(doc.before);
    const final = await compareFormats(page, doc);
    const underline = final.locator("[data-review-format] u");
    await expectUnderline(underline, css);
    await expect(underline).toHaveText("🙂夏");
    await doc.button("接受建议").click();
    await expect(doc.dialog).toContainText("暂无待处理的修订建议");
    await page.reload();
    await expect(body(page).locator("u")).toHaveText("🙂夏");
    await expectUnderline(body(page).locator("u"), css);
    expect((await doc.read()).revision).toBe(doc.before.revision + 1);
    checkedControl("文档", "开始 · 下划线样式", label);
    checkedControl("文档", "开始", "下划线更多选项");
  });
}

test("样式修订取消下划线时保留线型基准，协作者改线型后拦截接受", async ({ page, doc, request }) => {
  const range = { start: 0, end: 4 };
  const patch = (underlineStyle: "double" | "wavy") =>
    transact(request, doc.id, [
      { type: "patchInlineRange", blockId: doc.blockId, range, patch: { underline: true, underlineStyle } },
    ]);
  await patch("double");
  await page.reload();
  await expect(body(page).locator("u")).toHaveCSS("text-decoration-style", "double");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await dragSelection(page, 0, 2);
  await formatButton(page, "下划线").click();
  await expect(reviewPanel(page).locator("li")).toContainText(["取消下划线"]);
  const [thread] = (await doc.threads()).threads;
  expect(thread.suggestion?.format).toEqual({
    attribute: "underlineStyle",
    value: null,
    original: [{ count: 2, value: "double" }],
  });
  await patch("wavy");
  const before = await doc.read();
  expect((await doc.threads()).threads[0].anchorState).toBe("stale");
  const response = await request.patch(endpoint + "/" + doc.id + "/reviews/" + thread.threadId, {
    data: { state: "accepted", expectedStateVersion: thread.stateVersion },
  });
  expect(response.status()).toBe(409);
  expect(await doc.read()).toEqual(before);
});

test("数值修订同一范围字号与相对增减冲突，其他属性仍可预览", async ({ page, doc }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await dragSelection(page, 1, 3);
  await selectSize(page, "小一");
  await expect(reviewPanel(page).locator("li")).toContainText(["字号改为 24"]);
  await inlineButton(page, "减小字号").click();
  await expect(reviewPanel(page).locator("li")).toContainText(["减小字号"]);
  await inlineButton(page, "字体颜色").click();
  await expect(reviewPanel(page).locator("li")).toContainText(["字体颜色改为"]);
  const final = await compareFormats(page, doc);
  await expect(doc.dialog).toContainText("2 条建议未叠加");
  await expect(final.locator("[data-review-format]")).toHaveAttribute("data-review-format", "color");
  expect(await doc.read()).toEqual(doc.before);
  checkedControl("文档", "开始", "字体颜色");
  checkedControl("文档", "开始", "减小字号");
});
routedTest("数值修订发送失败重开后提示目标字号，重试保留选区和同一编号", async ({ page, doc }) => {
  await startTyping(page);
  const posted: string[] = [];
  let online = false;
  const failed = page.waitForResponse(res => res.url().endsWith("/" + doc.id + "/suggestions") && res.status() === 503, { timeout: 15000 });
  await page.route("**/artifacts/" + doc.id + "/suggestions", (route) => {
    posted.push(route.request().postDataJSON().threadId);
    return online ? route.continue() : route.fulfill({ status: 503, json: { error: "retry" } });
  });
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await dragSelection(page, 1, 3);
  await selectSize(page, "小一");
  const panel = reviewPanel(page);
  await failed;
  expect(posted[0]).toBeTruthy();
  await expect(panel).toContainText("批注发送失败");
  await page.reload();
  await expect(panel).toContainText("待发送格式建议 · 字号改为 24 磅");
  await expect(panel).toContainText("🙂夏");
  expect((await doc.threads()).threads).toHaveLength(0);
  online = true;
  await page.evaluate(() => window.dispatchEvent(new Event("online")));
  await expect(panel.locator("li")).toContainText("格式修订 · 字号改为 24 磅");
  expect(posted.length).toBeGreaterThan(1);
  expect(new Set(posted).size).toBe(1);
  expect((await doc.threads()).threads).toMatchObject([
    {
      threadId: posted[0],
      suggestion: { format: { attribute: "fontSize", value: 24, original: [{ count: 2, value: null }] } },
    },
  ]);
  expect(await doc.read()).toEqual(doc.before);
});
test("数值修订简约栏常用格式、上下标与字号增减只形成建议", async ({ page, doc }) => {
  await startTyping(page);
  await inlineButton(page, "工具栏切换").click();
  await page.getByRole("menuitem", { name: "简约工具栏", exact: true }).click();
  const toolbar = page.getByRole("toolbar", { name: "文档工具栏" });
  await dragSelection(page, 0, 2);
  for (const name of ["加粗", "斜体", "下划线", "删除线", "上标", "下标", "增大字号", "减小字号"]) {
    await toolbar.getByRole("button", { name, exact: true }).click();
    await expect(reviewPanel(page)).toContainText("格式修订 · " + name);
    checkedControl("文档", "简约", name);
  }
  expect((await doc.threads()).threads).toHaveLength(8);
  expect(await doc.read()).toEqual(doc.before);
});

test("修订卡片显示作者、时间和数量，支持回复、双向定位与逐条处理", async ({ page, doc }) => {
  await doc.suggest("first", 0, 2, "春🙂", "春日");
  await page.getByRole("button", { name: "审阅", exact: true }).click();
  const panel = reviewPanel(page);
  const card = (id: string) => panel.locator("[data-review-thread-id]").filter({ hasText: "修改" + id });
  const first = card("first");
  const second = card("tail");
  const button = (id: string, name: string) => card(id).getByRole("button", { name, exact: true });
  await expect(panel).toContainText("待处理修订（1）");
  await expect(first.locator("strong").first()).toContainText("替换");
  await expect(first.locator("bdi").first()).toHaveText("writer");
  await expect(first.locator("time").first()).toHaveAttribute("datetime", (await doc.threads()).threads[0].createdAt);
  await expect(first.locator("time").first()).toHaveText(/\d+:\d+/);
  for (const name of ["上一条修订", "下一条修订", "回复"]) {
    await expect(button("first", name)).toBeDisabled();
    checkedGuard("文档", "审阅 · 修订卡片", name);
  }
  await first.getByLabel("回复修订").fill("已核对日期");
  await button("first", "回复").click();
  await expect(first).toContainText("已核对日期");
  await doc.suggest("tail", 2, 4, "夏秋", "盛夏");
  await expect(panel).toContainText("待处理修订（2）");
  await button("first", "下一条修订").click();
  await expect(second).toHaveAttribute("aria-current", "location");
  await button("tail", "上一条修订").click();
  await expect(first).toHaveAttribute("aria-current", "location");
  await button("tail", "定位引用").click();
  await expect(second).toHaveAttribute("aria-current", "location");
  await expect.poll(() => page.evaluate(() => window.getSelection()?.toString())).toBe("夏秋");
  await button("tail", "拒绝").click();
  await expect(panel).toContainText("待处理修订（1）");
  await expect(second).toContainText("已拒绝");
  expect(await doc.read()).toEqual(doc.before);
  await button("first", "接受").click();
  await expect(panel).toContainText("待处理修订（0）");
  await expect(first).toContainText("已接受");
  const after = await doc.read();
  expect(after.revision).toBe(doc.before.revision + 1);
  expect(after.model.blocks[0].content?.text).toBe("春日夏秋");
  for (const name of ["上一条修订", "下一条修订", "回复修订", "回复", "定位引用", "拒绝", "接受"]) {
    checkedControl("文档", "审阅 · 修订卡片", name);
  }
});

test("行内标记显示文字和格式，按类型筛选不改原文或剪贴板，退出后可以正常编辑", async ({ page, doc }) => {
  await doc.suggest("tail", 2, 4, "夏秋", "盛夏");
  await startTyping(page);
  const source = body(page);
  const panel = reviewPanel(page);
  const text = panel.getByRole("checkbox", { name: "显示文字修订" });
  const format = panel.getByRole("checkbox", { name: "显示格式修订" });
  const added = source.locator("[data-review-added]");
  const removed = source.locator("[data-review-removed]");
  const bold = source.locator('[data-inline-format="bold"]');
  await expect(text).toBeChecked();
  await expect(format).toBeChecked();
  await expect(removed).toHaveText("夏秋");
  await expect(removed).toHaveCSS("text-decoration-line", "line-through");
  await expect(added).toHaveAttribute("data-review-added", "盛夏");
  expect(await added.evaluate(node => getComputedStyle(node, "::after").content)).toContain("盛夏");
  await selectOriginal(page, 0, 2);
  await formatButton(page, "加粗").click();
  await expect(bold).toHaveText("春🙂");
  await expect(bold).toHaveAttribute("title", "加粗");
  await expect(bold).toHaveCSS("border-bottom-style", "dotted");
  await text.uncheck();
  await expect(added).toHaveCount(0);
  await expect(removed).toHaveCount(0);
  await expect(bold).toHaveText("春🙂");
  await format.uncheck();
  await expect(source.locator("[data-inline-review]")).toHaveCount(0);
  await text.check();
  await expect(added).toHaveCount(1);
  await expect(bold).toHaveCount(0);
  await format.check();
  await expect(bold).toBeVisible();
  await expect(source).toHaveText("春🙂夏秋");
  await selectOriginal(page, 0, 4);
  const copy = await source.evaluate(node => {
    const data = new DataTransfer();
    node.dispatchEvent(new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: data }));
    return { text: data.getData("text/plain"), html: data.getData("text/html") };
  });
  expect(copy.text).toBe("春🙂夏秋");
  expect(copy.html).toContain("春🙂夏秋");
  expect(copy.html).not.toMatch(/data-inline-review|盛夏|<strong/);
  expect(await doc.read()).toEqual(doc.before);
  await reviewMode(page).click();
  await expect(source).toBeEditable();
  await expect(source.locator("[data-inline-review]")).toHaveCount(0);
  await expect(source).toHaveText("春🙂夏秋");
  await expect(panel).toContainText("待处理修订（2）");
  for (const name of ["显示文字修订", "显示格式修订"]) checkedControl("文档", "审阅 · 行内标记", name);
});

test("行内标记在关闭审阅栏后仍同步，单击插入打开对应卡片，拒绝后消失", async ({ page, doc }) => {
  await startTyping(page);
  const panel = reviewPanel(page);
  await panel.getByRole("button", { name: "关闭", exact: true }).click();
  await expect(panel).toBeHidden();
  await doc.suggest("point", 2, 2, "", "初夏");
  const inserted = body(page).locator("[data-review-added]");
  await expect(inserted).toHaveAttribute("data-review-added", "初夏");
  await expect(body(page)).toHaveText("春🙂夏秋");
  await inserted.click();
  const card = panel.locator('[aria-current="location"]');
  await expect(card).toContainText("修改point");
  await expect(directInput(page)).toBeHidden();
  await card.getByRole("button", { name: "拒绝", exact: true }).click();
  await expect(inserted).toHaveCount(0);
  await expect(card).toContainText("已拒绝");
  expect(await doc.read()).toEqual(doc.before);
});

test("行内标记跨段替换时跳过整条冲突建议，保留其他删除并支持打印隐藏", async ({ page, doc }) => {
  await doc.suggest("cross", 2, 4, "夏秋\n冬天", "盛夏\n寒冬", 2);
  await doc.suggest("delete", 0, 1, "春", "");
  await startTyping(page);
  const marks = page.locator(".block-editor__stage [data-review-added]");
  const removed = page.locator(".block-editor__stage [data-review-removed]");
  await expect(marks).toHaveCount(2);
  await expect(marks.first()).toHaveAttribute("data-review-added", "盛夏");
  await expect(marks.last()).toHaveAttribute("data-review-added", "寒冬");
  await expect(removed).toHaveText(["春", "夏秋", "冬天"]);
  await page.emulateMedia({ media: "print" });
  expect(await marks.first().evaluate(node => getComputedStyle(node, "::after").content)).toBe("none");
  await expect(removed.first()).toHaveCSS("text-decoration-line", "none");
  await page.emulateMedia({ media: "screen" });
  await doc.suggest("overlap", 3, 4, "秋", "深秋");
  await expect(reviewPanel(page)).toContainText("有 2 条修订无法在正文标记");
  await expect(marks).toHaveCount(0);
  await expect(removed).toHaveText(["春"]);
  await expect(reviewPanel(page).getByText("建议范围重叠", { exact: true })).toHaveCount(2);
  expect(await doc.read()).toEqual(doc.before);
});

test("点击行内替换定位卡片，修订模式直接接受后仍能继续提出建议", async ({ page, doc }) => {
  await doc.suggest("first", 0, 2, "春🙂", "暖春");
  await doc.suggest("last", 3, 4, "秋", "晚秋");
  await startTyping(page);
  const panel = reviewPanel(page);
  const first = body(page).locator("[data-review-removed]").first();
  await expect(first).toHaveText("春🙂");
  await first.click();
  const current = panel.locator('[aria-current="location"]');
  await expect(current).toContainText("修改first");
  await expect.poll(async () => {
    const card = await current.boundingBox();
    const mark = await first.boundingBox();
    return card && mark ? Math.abs(card.y - mark.y) : Infinity;
  }).toBeLessThan(45);
  await current.getByRole("button", { name: "接受", exact: true }).click();
  await expect(body(page)).toHaveText("暖春夏秋");
  await expect(body(page)).not.toBeEditable();
  await expect(panel).toContainText("待处理修订（1）");
  await expect(body(page).locator("[data-review-added]")).toHaveAttribute("data-review-added", "晚秋");
  await selectOriginal(page, 0, 2);
  await formatButton(page, "加粗").click();
  const format = panel.locator("li").filter({ hasText: "格式修订 · 加粗" });
  await expect(format).toBeVisible();
  await format.getByRole("button", { name: "接受", exact: true }).click();
  await expect(body(page).locator("strong")).toHaveText("暖春");
  await expect(body(page)).not.toBeEditable();
  const after = await doc.read();
  expect(after.revision).toEqual(doc.before.revision + 2);
  expect(after.model.blocks[0].content?.text).toBe("暖春夏秋");
});

routedTest("行内标记在读取失败时撤下，恢复后重新核对，不把旧记录当作可接受的建议", async ({ page, doc }) => {
  await doc.suggest("sync", 0, 2, "春🙂", "暖春");
  await startTyping(page);
  const mark = body(page).locator("[data-review-added]");
  const accept = reviewPanel(page).getByRole("button", { name: "接受", exact: true });
  await expect(mark).toHaveCount(1);
  const url = "**/artifacts/" + doc.id + "/reviews";
  const failed = page.waitForResponse(res => res.url().endsWith("/" + doc.id + "/reviews") && res.status() === 500, { timeout: 15000 });
  await page.route(url, route => route.fulfill({status: 500, json: {error:"busy"}}));
  await failed;
  await expect(reviewPanel(page)).toContainText("已隐藏行内标记");
  await expect(mark).toHaveCount(0);
  await expect(accept).toBeDisabled();
  await page.unroute(url);
  await expect(mark).toHaveCount(1);
  await expect(accept).toBeEnabled();
  expect(await doc.read()).toEqual(doc.before);
});

test("接受不等长的前缀修订，同段批注和后续建议移动到原字，重试不重复提交", async ({ request, doc }) => {
  const url = endpoint + "/" + doc.id;
  const base = doc.before.revision;
  const range = { blockId: doc.blockId, start: 2, end: 4 };
  const insert = async (key: string, start: number, end: number, originalText: string, replacement: string) => {
    const result = await request.post(url + "/suggestions", {
      data: {
        threadId: doc.id + key, messageId: doc.id + "-message-" + key, body: "建议" + key,
        anchor: { version: 2, revision: base, ranges: [{blockId:doc.blockId,start,end}] },
        suggestion: { originalText, replacement },
      },
    });
    expect([200, 201]).toContain(result.status());
  };
  const accept = async (key: string, status = 204) => {
    const response = await request.patch(url + "/reviews/" + doc.id + key, {
      data: { state: "accepted", expectedStateVersion: 0 },
    });
    expect(response.status()).toBe(status);
  };
  const comment = await request.post(url + "/reviews", {data:{
    threadId: doc.id + "note", messageId: crypto.randomUUID(), body: "确认季节",
    anchor: {version:2, revision:base, ranges:[range]},
  }});
  expect(comment.status()).toBe(201);
  await insert("prefix", 0, 2, "春🙂", "早春🌱时节");
  await insert("inside", 1, 2, "🙂", "花");
  await insert("later", 2, 4, "夏秋", "盛夏与秋天");
  await accept("prefix");
  await accept("prefix");
  await insert("later", 2, 4, "夏秋", "盛夏与秋天");
  const { threads } = await doc.threads();
  expect(threads).toHaveLength(4);
  for (const key of ["note", "later"]) {
    expect(threads.find(t => t.threadId === doc.id + key)).toMatchObject({
      anchorState:"current", quotedText:"夏秋", baseRevision:base, stateVersion:0,
      anchor: { revision:base+1, ranges:[{blockId:doc.blockId, start:5, end:7}] },
    });
  }
  const overlap = threads.find(t => t.threadId === doc.id + "inside");
  expect(overlap?.anchorState).toBe("stale");
  await accept("inside", 409);
  await accept("later");
  const after = await doc.read();
  expect(after.revision).toBe(base + 2);
  expect(after.model.blocks[0].content?.text).toBe("早春🌱时节盛夏与秋天");
});

const clearReviewLink = { type: "external", url: "https://example.com/source" } as const;
async function startStyledReview(page: Page, doc: Awaited<ReturnType<typeof setup>>, request: APIRequestContext) {
  await transact(request, doc.id, [
    { type: "patchInlineRange", blockId: doc.blockId, range: { start: 0, end: 4 },
      patch: { bold: true, italic: true, underline: true, underlineStyle: "wavy", strikethrough: true,
        fontFamily: "Arial", fontSize: 24, color: "#ff0000", shading: "#eeeeee", highlight: "#ffff00",
        charScale: 90, letterSpacing: 1.5, verticalAlign: "superscript" } },
    { type: "patchInlineRange", blockId: doc.blockId, range: { start: 1, end: 3 }, patch: { link: clearReviewLink } },
    { type: "patchInlineRange", blockId: "last", range: { start: 1, end: 4 }, patch: { italic: true } },
  ]);
  await page.reload();
  await expect(body(page).locator("a strong")).toHaveText("🙂夏");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  return doc.read();
}

test("清除格式修订专业栏跨段清除多种样式，预览与重开均保留链接和选区外样式", async ({ page, doc, request }, info) => {
  const before = await startStyledReview(page, doc, request);
  await selectOriginal(page, 1, 3, true);
  await inlineButton(page, "清除格式").click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 清除格式");
  await expect(body(page).locator("a strong")).toHaveText("🙂夏");
  expect(await doc.read()).toEqual(before);
  const [thread] = (await doc.threads()).threads;
  expect(thread.suggestion?.format).toMatchObject({ attribute: "clearFormat", original: [
    { count: 3, style: { bold: true, charScale: 90, link: null } },
    { count: 1, style: { italic: false } },
    { count: 2, style: { italic: true } },
  ] });
  const final = await compareFormats(page, doc);
  const reset = final.locator('[data-review-format="clearFormat"]');
  await expect(reset).toHaveText(["🙂夏秋", "冬天到"]);
  await expect(reset.locator("strong,em,u,s,[data-char-scale]")).toHaveCount(0);
  // Preview links are inert. The persisted URL is checked after acceptance below.
  await expect(reset.locator("a")).toHaveText("🙂夏");
  await expect(reset.locator("a")).not.toHaveAttribute("href");
  await expect(final.locator("strong")).toHaveText("春");
  await expect(final.locator("em")).toHaveText(["春", "了"]);
  await doc.dialog.screenshot({ path: info.outputPath("clear-compare.png") });
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const after = await doc.read();
  expect(after.revision).toBe(before.revision + 1);
  const [first, last] = after.model.blocks;
  expect(first.content?.text).toBe("春🙂夏秋");
  const linked = first.content!.runs[1];
  expect(linked).toMatchObject({ start: 1, end: 3, style: { link: clearReviewLink } });
  expect(Object.entries(linked.style).filter(([,v]) => v != null && v !== false)).toEqual([["link", clearReviewLink]]);
  expect(last.content?.runs).toMatchObject([{ start: 0, end: 3, style: { italic: false } }, { start: 3, end: 4, style: { italic: true } }]);
  await page.reload();
  await expect(body(page).locator("a")).toHaveAttribute("href", clearReviewLink.url);
  await expect(body(page).locator("strong")).toHaveText("春");
  await expect(body(page).locator("a")).toHaveText("🙂夏");
  checkedControl("文档", "开始", "清除格式");
});

test("清除格式修订简约栏拒绝后保留单元格原样，接受只重置选中的字符", async ({ page, doc, request }) => {
  await seedTable(request, doc.id);
  await transact(request, doc.id, [
    { type: "patchTableCellInlineRange", blockId: "table", rowId: "r1", cellId: "r1-b",
      range: { start: 0, end: 4 }, patch: { bold: true, link: clearReviewLink } },
  ]);
  const before = await doc.read();
  await page.reload();
  const cell = page.locator('[data-table-cell-id="r1-b"]');
  await expect(cell.locator("strong")).toHaveText("abcd");
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await inlineButton(page, "工具栏切换").click();
  await page.getByRole("menuitem", { name: "简约工具栏", exact: true }).click();
  await cell.click();
  await expect(directInput(page)).toBeFocused();
  await page.keyboard.press("End");
  await page.keyboard.press("Shift+ArrowLeft");
  await inlineButton(page, "清除格式").click();
  const panel = reviewPanel(page);
  await expect(cell.locator('[data-inline-format="clearFormat"]')).toHaveText("d");
  await panel.getByRole("button", { name: "拒绝", exact: true }).click();
  await expect(panel).toContainText("待处理修订（0）");
  expect(await doc.read()).toEqual(before);
  await formatButton(page, "清除格式").click();
  await expect(cell.locator('[data-inline-format="clearFormat"]')).toHaveText("d");
  await panel.getByRole("button", { name: "接受", exact: true }).click();
  await expect(panel).toContainText("待处理修订（0）");
  await expect(cell.locator("strong")).toHaveText(["abc"]);
  await expect(cell.locator("a")).toHaveText(["abc","d"]);
  await expect(cell.locator("a").last()).toHaveAttribute("href", clearReviewLink.url);
  expect((await doc.read()).revision).toBe(before.revision + 1);
  checkedControl("文档", "简约", "清除格式");
  checkedControl("文档", "审阅 · 格式修订", "建议清除格式");
});

test("清除格式修订拦截无样式和伪造范围，重叠建议不叠加，协作者改样式后拒绝旧建议", async ({ page, doc, request }) => {
  await startTyping(page);
  await selectOriginal(page, 0, 2);
  await expect(formatButton(page, "加粗")).toBeEnabled();
  await expect(formatButton(page, "清除格式")).toBeDisabled();
  checkedGuard("文档", "审阅 · 格式修订", "建议清除格式");
  const url = endpoint + "/" + doc.id;
  const propose = (count: number, style: object) => request.post(url + "/suggestions", { data: {
    threadId: crypto.randomUUID(), messageId: crypto.randomUUID(), body: "重置",
    anchor: { version: 2, revision: doc.before.revision, ranges: [{ blockId: doc.blockId, start: 0, end: 2 }] },
    suggestion: { originalText: "春🙂", replacement: "春🙂", format: { attribute: "clearFormat", original: [{ count, style }] } },
  } });
  expect((await propose(2, {})).status()).toBe(400);
  expect((await propose(3, { bold: true })).status()).toBe(409);
  expect((await propose(2, { link: clearReviewLink })).status()).toBe(409);
  expect((await doc.threads()).threads).toHaveLength(0);
  await reviewMode(page).click();
  const before = await startStyledReview(page, doc, request);
  await selectOriginal(page, 0, 2);
  await formatButton(page, "清除格式").click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 清除格式");
  const [thread] = (await doc.threads()).threads;
  await formatButton(page, "加粗").click();
  await expect(reviewPanel(page)).toContainText("待处理修订（2）");
  const final = await compareFormats(page, doc);
  await expect(doc.dialog).toContainText("2 条建议未叠加");
  await expect(final.locator("[data-review-format]")).toHaveCount(0);
  expect(await doc.read()).toEqual(before);
  const patch = (patch: Extract<DocumentCommand, { type: "patchInlineRange" }>["patch"]) =>
    transact(request, doc.id, [{ type: "patchInlineRange", blockId: doc.blockId, range: { start: 0, end: 1 }, patch }]);
  const state = async () => (await doc.threads()).threads.find(t => t.threadId === thread.threadId)?.anchorState;
  await patch({ link: clearReviewLink });
  expect(await state()).toBe("current");
  await patch({ letterSpacing: 2 });
  expect(await state()).toBe("stale");
  const changed = await doc.read();
  const response = await request.patch(url + "/reviews/" + thread.threadId, {
    data: { state: "accepted", expectedStateVersion: thread.stateVersion },
  });
  expect(response.status()).toBe(409);
  expect(await doc.read()).toEqual(changed);
});


for (const mode of ["专业", "简约"] as const) {
  test("段落对齐修订" + mode + "工具栏依次对齐两段，每次接受只写一个版本", async ({ page, doc }) => {
    test.setTimeout(55000);
    await startTyping(page);
    await page.getByRole("tab", { name: "开始", exact: true }).click();
    if (mode === "简约") {
      await inlineButton(page, "工具栏切换").click();
      await page.getByRole("menuitem", { name: "简约工具栏", exact: true }).click();
    }
    const panel = reviewPanel(page);
    const paragraphs = page.locator(".block-row__content");
    for (const [name, align, wordBreak] of [
      ["居中对齐", "center", false], ["右对齐", "right", false],
      ["分散对齐", "justify", true], ["两端对齐", "justify", false], ["左对齐", "left", false],
    ] as const) {
      const before = await doc.read();
      await selectOriginal(page, 1, 2, true);
      await inlineButton(page, name).click();
      await expect(panel).toContainText("格式修订 · 段落" + name);
      await expect(page.locator('[data-inline-format="paragraphAlignment"]')).toHaveText(["春🙂夏秋","冬天到了"]);
      expect(await doc.read()).toEqual(before);
      await panel.getByRole("button", { name: "接受", exact: true }).click();
      await expect(panel).toContainText("待处理修订（0）");
      await expect(paragraphs.first()).toHaveCSS("text-align", align);
      await expect(paragraphs.last()).toHaveCSS("text-align-last", wordBreak ? "justify" : "auto");
      const after = await doc.read();
      expect(after.revision).toBe(before.revision + 1);
      expect(after.model.blocks).toEqual(before.model.blocks.map(block => ({
        ...block, presentation: { ...block.presentation, align, wordBreak },
      })));
      await selectOriginal(page, 0, 2);
      await expect(formatButton(page, "加粗")).toBeEnabled();
      await expect(inlineButton(page, name)).toBeDisabled();
      checkedControl("文档", mode === "专业" ? "开始" : "简约", name);
    }
  });
}

test("段落对齐修订跨段保留缩进和字形，分散对齐按整段预览，接受后重开", async ({ page, doc, request }, info) => {
  await transact(request, doc.id, [
    { type: "setBlockPresentation", blockId: "last", patch: { align: "right", firstLineIndent: 2 } },
    { type: "patchInlineRange", blockId: doc.blockId, range: { start: 1, end: 3 }, patch: { bold: true } },
  ]);
  const before = await doc.read();
  await page.reload();
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await selectOriginal(page, 2, 2, true);
  await inlineButton(page, "分散对齐").click();
  const panel = reviewPanel(page);
  await expect(panel).toContainText("格式修订 · 段落分散对齐");
  const [thread] = (await doc.threads()).threads;
  expect(thread.suggestion).toEqual({
    originalText: "夏秋\n冬天", replacement: "夏秋\n冬天",
    format: { attribute: "paragraphAlignment", value: { align: "justify", wordBreak: true },
      original: [{align:"justify",wordBreak:false},{align:"right",wordBreak:false}] },
  });
  await formatButton(page, "斜体").click();
  await expect(panel).toContainText("待处理修订（2）");
  const active = panel.locator('li[aria-current="location"]');
  await expect(active).toContainText("格式修订 · 斜体");
  await expect(active.getByRole("button", { name: "接受", exact: true })).toBeInViewport();
  await page.screenshot({ path: info.outputPath("alignment.png") });
  const final = await compareFormats(page, doc);
  const old = doc.dialog.getByRole("article", { name: "原始正文" });
  for (const [i, align] of ["justify","right"].entries()) {
    await expect(old.locator("p").nth(i)).toHaveCSS("text-align", align);
    await expect(final.locator("p").nth(i)).toHaveCSS("text-align", "justify");
    await expect(final.locator("p").nth(i)).toHaveCSS("text-align-last", "justify");
  }
  await expect(final.locator('[data-review-format="paragraphAlignment"]')).toHaveText(["春🙂夏秋", "冬天到了"]);
  await expect(final.locator("strong")).toHaveText(["🙂","夏"]);
  await expect(final.locator('[data-review-format="italic"]')).toHaveText(["夏秋","冬天"]);
  await final.locator('[data-review-format="paragraphAlignment"]').first().click({ position: { x: 3, y: 7 } });
  await expect(doc.dialog).toContainText("格式修订 · 段落分散对齐");
  await doc.dialog.screenshot({ path: info.outputPath("alignment-compare.png") });
  expect(await doc.read()).toEqual(before);
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("共 1 条建议");
  await doc.button("拒绝建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const after = await doc.read();
  expect(after.revision).toBe(before.revision + 1);
  expect(after.model.blocks).toEqual(before.model.blocks.map(block => ({
    ...block, presentation: { ...block.presentation, align: "justify", wordBreak: true },
  })));
  await page.reload();
  await expect(body(page)).toHaveCSS("text-align-last", "justify");
  await expect(body(page).locator("strong")).toHaveText("🙂夏");
});

test("段落对齐修订同段不同位置仍冲突，其他段可预览，远端改对齐后拒绝旧建议", async ({ page, doc, request }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await selectOriginal(page, 0, 1);
  await inlineButton(page, "居中对齐").click();
  await expect(reviewPanel(page)).toContainText("格式修订 · 段落居中对齐");
  const [first] = (await doc.threads()).threads;
  await selectOriginal(page, 3, 4);
  await inlineButton(page, "右对齐").click();
  await expect(reviewPanel(page)).toContainText("有 2 条修订无法在正文标记");
  const url = endpoint + "/" + doc.id;
  const submit = async (blockId: string, wordBreak: boolean) => request.post(url + "/suggestions", { data: {
    threadId: crypto.randomUUID(), messageId: crypto.randomUUID(), body: "建议对齐",
    anchor: { version: 2, revision: doc.before.revision, ranges: [{ blockId, start: 0, end: 1 }] },
    suggestion: { originalText: "冬", replacement: "冬", format: { attribute: "paragraphAlignment",
      original: [{ align: "justify", wordBreak: false }], value: { align: "right", wordBreak } } },
  } });
  expect((await submit("last", true)).status()).toBe(400);
  expect((await submit("last", false)).status()).toBe(201);
  await expect(reviewPanel(page)).toContainText("待处理修订（3）");
  const final = await compareFormats(page, doc);
  await expect(doc.dialog).toContainText("2 条建议未叠加");
  await expect(final.locator("p").first()).toHaveCSS("text-align", "justify");
  await expect(final.locator("p").last()).toHaveCSS("text-align", "right");
  await transact(request, doc.id, [
    { type: "setBlockPresentation", blockId: doc.blockId, patch: { align: "justify", wordBreak: true } },
  ]);
  const changed = await doc.read();
  expect((await doc.threads()).threads.find(t => t.threadId === first.threadId)?.anchorState).toBe("stale");
  const accept = await request.patch(url + "/reviews/" + first.threadId, {
    data: { state: "accepted", expectedStateVersion: first.stateVersion },
  });
  expect(accept.status()).toBe(409);
  expect(await doc.read()).toEqual(changed);
});

test("段落对齐修订禁止用单元格文本修改整张表", async ({ page, doc, request }) => {
  await seedTable(request, doc.id);
  const before = await doc.read();
  await page.reload();
  await page.getByRole("tab", { name: "审阅", exact: true }).click();
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await page.locator('[data-table-cell-id="r1-b"]').click();
  await expect(directInput(page)).toBeFocused();
  await page.keyboard.press("End");
  await page.keyboard.press("Shift+ArrowLeft");
  await expect(formatButton(page, "加粗")).toBeEnabled();
  for (const name of ["居中对齐","右对齐","两端对齐","分散对齐"]) await expect(inlineButton(page, name)).toBeDisabled();
  const result = await request.post(endpoint + "/" + doc.id + "/suggestions", { data: {
    threadId: crypto.randomUUID(), messageId: crypto.randomUUID(), body: "不应修改整张表",
    anchor: { version: 2, revision: before.revision, ranges: [{ blockId: "table", rowId: "r1", cellId: "r1-b", start: 3, end: 4 }] },
    suggestion: { originalText: "d", replacement: "d", format: { attribute: "paragraphAlignment",
      original: [{ align: "left", wordBreak: false }], value: { align: "right", wordBreak: false } } },
  } });
  expect(result.status()).toBe(400);
  expect((await doc.threads()).threads).toHaveLength(0);
  expect(await doc.read()).toEqual(before);
});


test("段落对齐修订选区结束于下一段开头时不修改后一段", async ({ page, doc }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await selectOriginal(page, 1, 0, true);
  await inlineButton(page, "右对齐").click();
  const panel = reviewPanel(page);
  await expect(panel).toContainText("格式修订 · 段落右对齐");
  await expect(page.locator('[data-inline-format="paragraphAlignment"]')).toHaveText(["春🙂夏秋"]);
  expect((await doc.threads()).threads[0]).toMatchObject({
    anchor: { ranges: [{ blockId: doc.blockId, start: 1, end: 4 }] },
    suggestion: { originalText: "🙂夏秋", format: { original: [{ align: "justify", wordBreak: false }] } },
  });
  await panel.getByRole("button", { name: "接受", exact: true }).click();
  await expect(panel).toContainText("待处理修订（0）");
  const after = await doc.read();
  expect(after.model.blocks[0].presentation.align).toBe("right");
  expect(after.model.blocks[1]).toEqual(doc.before.model.blocks[1]);
  expect(after.revision).toBe(doc.before.revision + 1);
});

test("字符间距连续微调只发一条修订，接受后保留十分之一磅精度", async ({ page, doc }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await dragSelection(page, 0, 2);
  await inlineButton(page, "字符间距").click();
  const popup = page.getByRole("dialog", { name: "字符间距" });
  await popup.getByRole("button", { name: "减少字符间距" }).click({ clickCount: 2 });
  await popup.getByRole("button", { name: "增加字符间距" }).click();
  await expect(popup).toContainText("紧缩 -0.1 磅");
  expect((await doc.threads()).threads).toHaveLength(0);
  await popup.getByRole("button", { name: "应用", exact: true }).click();
  await expect(reviewPanel(page)).toContainText("字符间距改为 紧缩 -0.1 磅");
  // The optimistic card can render before the server confirms the suggestion.
  await expect.poll(async () => (await doc.threads()).threads.length).toBe(1);
  expect(await doc.read()).toEqual(doc.before);
  const final = await compareFormats(page, doc);
  await expect(final.locator("[data-review-format] [data-run-start]")).toHaveText("春🙂");
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  await page.reload();
  await expect(body(page).locator('[data-run-start="0"]')).toHaveText("春🙂");
  const after = await doc.read();
  expect(after.revision).toBe(doc.before.revision + 1);
  const runs = after.model.blocks[0].content!.runs;
  expect(runs[0].style.letterSpacing).toBeCloseTo(-2 / 15, 6);
  expect(runs[1].style.letterSpacing ?? null).toBeNull();
});

test("修订模式新增格式快捷键只产生建议，不写入正文或触发剪切", async ({ page, doc }) => {
  await startTyping(page);
  await dragSelection(page, 1, 3);
  for (const [key, label] of [
    ["ControlOrMeta+Shift+x", "删除线"],
    ["ControlOrMeta+Shift+Period", "上标"],
    ["ControlOrMeta+Shift+Comma", "下标"],
    ["Alt+Period", "增大字号"],
    ["Alt+Comma", "减小字号"],
  ]) {
    await page.keyboard.press(key);
    await expect(reviewPanel(page)).toContainText("格式修订 · " + label);
    expect(await doc.read()).toEqual(doc.before);
  }
  await expect.poll(async () => (await doc.threads()).threads.length).toBe(5);
});

test("五种段落对齐快捷键只提整段建议，接受才改正文，缩进不绕过修订模式", async ({ page, doc }) => {
  await startTyping(page);
  const panel = reviewPanel(page);
  for (const [key, name, align, wordBreak] of [
    ["Shift+l", "左对齐", "left", false], ["e", "居中对齐", "center", false],
    ["Shift+r", "右对齐", "right", false], ["Shift+j", "分散对齐", "justify", true], ["j", "两端对齐", "justify", false],
  ] as const) {
    const before = await doc.read();
    await dragSelection(page, 1, 3);
    await page.keyboard.press("ControlOrMeta+Shift+m");
    await page.keyboard.press("ControlOrMeta+" + key);
    await expect(panel).toContainText("格式修订 · 段落" + name);
    await expect(page.locator('[data-inline-format="paragraphAlignment"]')).toHaveText("春🙂夏秋");
    expect(await doc.read()).toEqual(before);
    await panel.getByRole("button", { name: "接受", exact: true }).click();
    await expect(panel).toContainText("待处理修订（0）");
    const after = await doc.read();
    expect(after.revision).toBe(before.revision + 1);
    const [first, second] = before.model.blocks;
    expect(after.model.blocks).toEqual([{ ...first, presentation: { ...first.presentation, align, wordBreak } }, second]);
  }
});

test("跨段行距、缩进和段间距修订拒绝不写正文，接受仅更新对应字段", async ({ page, doc }) => {
  test.setTimeout(60000);
  await startTyping(page);
  await page.getByRole("tab", { name:"开始", exact:true }).click();
  const panel = reviewPanel(page);
  for (const [field, label, accept] of [
    ["lineHeight","1.5 倍行距",false],["lineHeight","1.5 倍行距",true],
    ["spacingBefore","段前增加间距",true],["spacingAfter","段后增加间距",true],
    ["indentStart","增加缩进",true],["indentStart","减少缩进",true],
  ] as const) {
    const before = await doc.read();
    await selectOriginal(page,1,2,true);
    if (field === "indentStart") await inlineButton(page,label).click();
    else {
      await inlineButton(page,"调整行距").click();
      await page.getByRole("menuitem",{ name:label, exact:true }).click();
    }
    await expect(page.locator('[data-inline-format="' + field + '"]')).toHaveText(["春🙂夏秋","冬天到了"]);
    expect(await doc.read()).toEqual(before);
    await panel.getByRole("button",{name:accept ? "接受" : "拒绝",exact:true}).click();
    await expect(panel).toContainText("待处理修订（0）");
    const after = await doc.read();
    if (!accept) { expect(after).toEqual(before); continue; }
    expect(after.revision).toBe(before.revision+1);
    for (const [i, block] of after.model.blocks.entries()) {
      const old = before.model.blocks[i];
      expect(block).toEqual({...old,presentation:{...old.presentation,[field]:block.presentation[field]}});
      if (i < 2) {
        if (field === "lineHeight") expect(block.presentation[field]).toBe(1.5);
        else if (field === "indentStart") expect(block.presentation[field] > 0).toBe(label === "增加缩进");
        else expect(block.presentation[field]).toBe(Number(old.presentation[field]) + 6);
      }
    }
  }
});

test("跨段行距四种修订视图区分原文和最终排版", async ({ page, doc }) => {
  await startTyping(page);
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  await selectOriginal(page, 1, 2, true);
  await inlineButton(page, "调整行距").click();
  await page.getByRole("menuitem", { name: "1.5 倍行距", exact: true }).click();
  await expect(page.locator('[data-inline-format="lineHeight"]')).toHaveCount(2);
  const final = await compareFormats(page, doc);
  const old = doc.dialog.getByRole("article", { name: "原始正文" });
  const heights = (article: typeof old) => article.locator("p").evaluateAll(nodes => nodes.map(node => node.style.lineHeight));
  await expect(final.locator('[data-review-format="lineHeight"]')).toHaveText(["春🙂夏秋","冬天到了"]);
  const original = await heights(old);
  expect(await heights(final)).toEqual(["1.5","1.5"]);
  expect(original).not.toEqual(["1.5","1.5"]);
  await doc.button("原始状态").click();
  await expect(old).toBeVisible();
  expect(await heights(old)).toEqual(original);
  await doc.button("最终状态").click();
  await expect(final).toBeVisible();
  expect(await heights(final)).toEqual(["1.5","1.5"]);
  await doc.button("显示标记").click();
  await expect(doc.dialog.locator('[data-review-format="lineHeight"]')).toHaveCount(2);
  expect(await doc.read()).toEqual(doc.before);
});

test("评论提及按姓名列出有权限的同名成员，撤权后重新查询", async ({page,doc,request}) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "使用本地组织目录");
  const url = endpoint + "/" + doc.id;
  for (const user of ["design-01","pm-01"]) {
    expect((await request.put(url+"/collaborators/"+user,{data:{role:"editor"}})).status()).toBe(204);
  }
  await startTyping(page);
  await selectOriginal(page, 0, 1);
  const panel = reviewPanel(page);
  const input = panel.getByRole("textbox",{name:"评论内容"});
  await input.fill("请 @林安");
  const list = panel.getByRole("listbox",{name:"可提及的协作者"});
  await expect(list.getByRole("option")).toHaveCount(2);
  await expect(list).toContainText("设计部 · @design-01");
  await expect(list).toContainText("产品部 · @pm-01");
  await list.getByRole("option",{name:/design-01/}).click();
  await expect(input).toHaveValue("请 @design-01 ");
  expect((await request.delete(url+"/collaborators/design-01")).status()).toBe(204);
  await input.fill("请 @");
  await expect(list).toContainText("@pm-01");
  await expect(list).not.toContainText("@design-01");
  await expect(list).not.toContainText("@design-02");
  await input.fill("请 @林安");
  await input.press("Enter");
  await expect(input).toHaveValue("请 @pm-01 ");
  await panel.getByRole("button",{name:"添加评论"}).click();
  await expect.poll(async () => (await doc.threads()).threads[0]?.messages[0]?.mentions).toEqual(["pm-01"]);
  expect(await doc.read()).toEqual(doc.before);
});

test("列表层级修订与普通段落混选，拒绝不落盘，接受保留编号并拦截过期样式", async ({page,request,doc}) => {
  test.setTimeout(60000);
  const list = { kind:"ordered",level:1,continuePrevious:true } as const;
  const blockId = doc.blockId;
  await transact(request, doc.id, [{type:"setBlockPresentation",blockId,patch:{list,indentStart:1}}]);
  await openDocument(page, doc.id);
  await page.getByRole("tab", {name:"审阅",exact:true}).click();
  await startTyping(page);
  await page.getByRole("tab",{name:"开始",exact:true}).click();
  const panel = reviewPanel(page);
  for (const action of ["拒绝","接受","并发"] as const) {
    const before = await doc.read();
    await selectOriginal(page,1,2,true);
    await inlineButton(page,action === "并发" ? "减少缩进" : "增加缩进").click();
    await expect(page.locator('[data-inline-format="indentStart"]')).toHaveText(["春🙂夏秋","冬天到了"]);
    expect(await doc.read()).toEqual(before);
    if (action === "并发") {
      const thread = (await doc.threads()).threads.find(t => t.state === "open")!;
      await transact(request, doc.id, [{type:"setBlockPresentation",blockId,
        patch:{list:{kind:"bullet",level:2}}}]);
      const changed = await doc.read();
      const result = await request.patch(endpoint+"/"+doc.id+"/reviews/"+thread.threadId,{
        data:{state:"accepted",expectedStateVersion:thread.stateVersion},
      });
      expect(result.status()).toBe(409);
      expect(await doc.read()).toEqual(changed);
      expect((await doc.threads()).threads.find(t => t.threadId === thread.threadId)?.anchorState).toBe("stale");
      continue;
    }
    await panel.getByRole("button",{name:action,exact:true}).click();
    await expect(panel).toContainText("待处理修订（0）");
    const after = await doc.read();
    if (action === "拒绝") expect(after).toEqual(before);
    else {
      expect(after.revision).toBe(before.revision+1);
      expect(after.model.blocks[0].presentation).toMatchObject({list:{...list,level:2},indentStart:2});
      expect(after.model.blocks[1].presentation.indentStart).toBeGreaterThan(0);
      expect(after.model.blocks[1].presentation.list ?? null).toBeNull();
    }
  }
});

test("合并段落修订明确选择，标记保留原文，并排最终状态与接受后相同", async ({ page, doc }) => {
  await startTyping(page);
  const panel = reviewPanel(page);
  await selectOriginal(page, 2, 2, true);
  await panel.getByRole("button", { name: "使用当前选区" }).click();
  const join = panel.getByRole("button", { name: "建议合并段落", exact: true });
  await expect(join).toBeEnabled();
  await panel.getByLabel("建议替换为").fill("上\n下");
  await expect(join).toBeDisabled();
  await panel.getByLabel("建议替换为").fill("暖🌱");
  await join.click();
  await expect(panel).toContainText("待处理修订（1）");
  await expect(body(page).locator("[data-join-next]")).toHaveCount(1);
  await expect(body(page)).toHaveText("春🙂夏秋");
  expect((await doc.threads()).threads[0].suggestion).toEqual({
    originalText: "夏秋\n冬天", replacement: "暖🌱", structure: "joinParagraphs",
  });
  const final = await compareFormats(page, doc);
  await expect(doc.dialog.getByRole("article", { name: "原始正文" }).locator("p")).toHaveText(["春🙂夏秋", "冬天到了"]);
  await expect(final.locator("p")).toHaveText(["春🙂暖🌱到了"]);
  await doc.button("原始状态").click();
  await expect(doc.dialog.locator("article p")).toHaveText(["春🙂夏秋", "冬天到了"]);
  await doc.button("最终状态").click();
  await expect(doc.dialog.locator("article p")).toHaveText(["春🙂暖🌱到了"]);
  await doc.button("显示标记").click();
  await expect(doc.dialog.getByTitle("删除段落分隔符")).toHaveText("¶");
  expect(await doc.read()).toEqual(doc.before);
  await doc.button("接受建议").click();
  await expect(doc.dialog).toContainText("暂无待处理的修订建议");
  const after = await doc.read();
  expect(after.revision).toBe(doc.before.revision + 1);
  expect(after.model.root).toEqual([doc.blockId]);
  expect(after.model.blocks.map(b => b.content?.text)).toEqual(["春🙂暖🌱到了"]);
  await page.reload();
  await expect(body(page)).toHaveText("春🙂暖🌱到了");
  await page.getByRole("tab", { name: "开始", exact: true }).click();
  const rows = page.locator(".block-row__content");
  await page.getByRole("button", { name: "撤销", exact: true }).click();
  await expect(rows).toHaveText(["春🙂夏秋", "冬天到了"]);
  await expect.poll(async () => (await doc.read()).model).toEqual(doc.before.model);
  await page.getByRole("button", { name: "重做", exact: true }).click();
  await expect(rows).toHaveText(["春🙂暖🌱到了"]);
  await expect.poll(async () => (await doc.read()).model).toEqual(after.model);
  expect((await doc.read()).revision).toBe(after.revision + 2);
});

function joinRequest(doc: Awaited<ReturnType<typeof setup>>) {
  return {
    threadId: crypto.randomUUID(), messageId: crypto.randomUUID(), body: "合并段落",
    anchor: { version: 2, revision: doc.before.revision, ranges: [
      { blockId: doc.blockId, start: 2, end: 4 }, { blockId: "last", start: 0, end: 2 },
    ] },
    suggestion: { originalText: "夏秋\n冬天", replacement: "", structure: "joinParagraphs" },
  };
}

test("合并段落修订删除跨段选区，另一作者的尾部评论和独立建议随文本移动，重复接受不重写", async ({ request, doc }) => {
  const url = endpoint + "/" + doc.id;
  const headers = { "x-oo-user": "writer" };
  const data = joinRequest(doc);
  expect((await request.post(url + "/suggestions", { data })).status()).toBe(201);
  for (const kind of ["reviews", "suggestions"]) {
    const response = await request.post(url + "/" + kind, { headers, data: {
      threadId: crypto.randomUUID(), messageId: crypto.randomUUID(), body: "保留段尾",
      anchor: { version: 2, revision: doc.before.revision, ranges: [{ blockId: "last", start: 2, end: 4 }] },
      ...(kind === "suggestions" && { suggestion: { originalText: "到了", replacement: "来了" } }),
    } });
    expect(response.status(), await response.text()).toBe(201);
  }
  const layoutId = crypto.randomUUID();
  const alignment = await request.post(url + "/suggestions", { data: {
    threadId: layoutId, messageId: crypto.randomUUID(), body: "只对末段右对齐",
    anchor: { version: 2, revision: doc.before.revision, ranges: [{ blockId: "last", start: 2, end: 4 }] },
    suggestion: { originalText: "到了", replacement: "到了", format: { attribute: "paragraphAlignment",
      original: [{ align: doc.before.model.blocks[1].presentation.align, wordBreak: false }], value: { align: "right", wordBreak: false } } },
  } });
  expect(alignment.status(), await alignment.text()).toBe(201);
  const accept = (id: string) => request.patch(url + "/reviews/" + id, { data: { state: "accepted", expectedStateVersion: 0 } });
  expect((await accept(data.threadId)).ok()).toBeTruthy();
  expect((await accept(data.threadId)).ok()).toBeTruthy();
  const after = await doc.read();
  expect(after.revision).toBe(doc.before.revision + 1);
  expect(after.model.blocks.map(b => b.content?.text)).toEqual(["春🙂到了"]);
  expect((await doc.threads()).threads.find(t => t.threadId === layoutId)?.anchorState).toBe("detached");
  expect((await accept(layoutId)).status()).toBe(409);
  const others = (await doc.threads()).threads.filter(t => t.authorId === "writer");
  expect(others).toHaveLength(2);
  for (const t of others) {
    expect(t.anchorState).toBe("current");
    expect(t.anchor?.ranges).toEqual([{ blockId: doc.blockId, start: 2, end: 4 }]);
  }
  expect((await accept(others.find(t => t.suggestion)!.threadId)).ok()).toBeTruthy();
  expect((await doc.read()).model.blocks[0].content?.text).toBe("春🙂来了");
});

test("合并段落修订拒绝非法请求，撤权和纯版式并发变更都能阻止接受，拒绝不改正文", async ({ request, doc }) => {
  const url = endpoint + "/" + doc.id;
  const data = joinRequest(doc);
  for (const extra of [{ replacement: "上\n下" }, { structure: "split" }]) {
    const result = await request.post(url + "/suggestions", { data: { ...data, suggestion: { ...data.suggestion, ...extra } } });
    expect([400, 422]).toContain(result.status());
  }
  expect((await request.post(url + "/suggestions", { data })).status()).toBe(201);
  const decide = (state: string, headers = {}) => request.patch(url + "/reviews/" + data.threadId, {
    headers, data: { state, expectedStateVersion: 0 },
  });
  expect((await request.delete(url + "/collaborators/writer")).ok()).toBeTruthy();
  for (const state of ["accepted", "rejected"]) {
    expect([403, 404]).toContain((await decide(state, { "x-oo-user": "writer" })).status());
  }
  expect(await doc.read()).toEqual(doc.before);
  await transact(request, doc.id, [{ type: "setBlockPresentation", blockId: "last", patch: { pageBreakBefore: true } }]);
  const changed = await doc.read();
  expect((await doc.threads()).threads[0].anchorState).toBe("stale");
  expect((await decide("accepted")).status()).toBe(409);
  expect((await decide("rejected")).ok()).toBeTruthy();
  expect(await doc.read()).toEqual(changed);
  const fresh = joinRequest(doc);
  fresh.anchor.revision = changed.revision;
  expect((await request.post(url + "/suggestions", { data: fresh })).status()).toBe(400);
});

test("合并段落修订在正文跨段删除可显式移除换行，也可取消和拒绝", async ({ page, doc }) => {
  await startTyping(page);
  const panel = reviewPanel(page);
  const merge = page.getByRole("button", { name: "合并段落并提交修订", exact: true });
  for (const action of ["cancel", "button", "keyboard"]) {
    await selectOriginal(page, 2, 2, true);
    await page.keyboard.press("Backspace");
    await expect(merge).toBeEnabled();
    if (action === "cancel") {
      await page.keyboard.press("Escape");
      await expect(merge).toHaveCount(0);
      expect((await doc.threads()).threads).toHaveLength(0);
      continue;
    }
    if (action === "button") await merge.click();
    else await page.keyboard.press("ControlOrMeta+Enter");
    await expect(panel).toContainText("待处理修订（1）");
    const active = (await doc.threads()).threads.filter(t => t.state === "open");
    expect(active.map(t => t.suggestion)).toEqual([
      { originalText: "夏秋\n冬天", replacement: "", structure: "joinParagraphs" },
    ]);
    await panel.getByRole("button", { name: action === "button" ? "拒绝" : "接受", exact: true }).click();
    await expect(panel).toContainText("待处理修订（0）");
    if (action === "button") expect(await doc.read()).toEqual(doc.before);
  }
  await expect(body(page)).toHaveText("春🙂到了");
  expect((await doc.read()).revision).toBe(doc.before.revision + 1);
});
