import { expect, test, type Page, type APIRequestContext } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope, PageColumns } from "@open-office/schema/artifact";
import { openDocument, createDocumentFixture, deleteFixture, waitForPersistedText } from "../support/fixtures.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { select } from "../support/formattedDocument.js";
const base = "http://127.0.0.1:8788/api/artifacts/";
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true }).click();
const button = (page: Page, name: string) =>
  page.locator(".doc-ribbon__card").getByRole("button", { name, exact: true });
const panel = (page: Page) => page.getByRole("complementary", { name: "文档审阅" });
async function prepare(request: APIRequestContext, id: string, columns: PageColumns, count: number) {
  const read = async () =>
    ((await (await request.get(base + id + "/snapshot")).json()) as SnapshotEnvelope).artifact;
  const { revision, payload } = await read();
  if (payload.kind !== "document") throw Error("需文档");
  const first = payload.data.blocks[0]!;
  const commands: DocumentCommand[] = [
    {
      type: "setPageSetup",
      pageSetup: { width: 420, height: 320, marginTop: 32, marginBottom: 32, marginLeft: 36, marginRight: 36 },
    },
    { type: "setPageAppearance", appearance: { columns, shading: "#FFFFFF", watermark: null } },
    { type: "replaceBlockText", blockId: first.id, content: { text: "季度进展", runs: [] } },
  ];
  for (let i = 1; i < count; i++)
    commands.push({
      type: "insertBlock",
      index: i,
      block: {
        ...first,
        id: "report-" + i,
        content: { text: "事项 " + i, runs: [] },
        presentation: { ...first.presentation, pageBreakBefore: i === 3 },
      },
    });
  const transactionId = crypto.randomUUID();
  const res = await request.post(base + id + "/transactions", {
    headers: { "If-Match": '"' + revision + '"', "x-transaction-id": transactionId },
    data: {
      protocolVersion: 1,
      transactionId,
      intentId: transactionId,
      artifactId: id,
      actorId: "e2e-page",
      baseRevision: revision,
      origin: "local",
      commands: commands.map((payload) => ({
        commandId: crypto.randomUUID(),
        typeId: "document." + payload.type,
        payload,
      })),
    },
  });
  expect(res.ok(), await res.text()).toBeTruthy();
  return read;
}
test("分页视图可输入并跨页重排，分页符、标尺、缩放与视图偏好不破坏正文", async ({ page, request }, info) => {
  const file = await createDocumentFixture(request, "季度进展");
  try {
    const read = await prepare(request, file.artifactId, "single", 6);
    const initial = await read();
    await openDocument(page, file.artifactId);
    const stage = page.locator(".block-editor__stage");
    const slot = (i: number) => stage.locator("[data-virtual-block-id]").nth(i);
    const ruler = page.getByLabel("文档标尺", { exact: true });
    await tab(page, "页面");
    await expect(button(page, "标尺")).toBeDisabled();
    await tab(page, "视图");
    await button(page, "分页视图").click();
    await expect(stage).toHaveAttribute("data-sheet-count", "2");
    await expect(slot(2)).toHaveAttribute("data-sheet", "1");
    await expect(slot(3)).toHaveAttribute("data-sheet", "2");
    const y = (i: number) => slot(i).evaluate((el) => el.getBoundingClientRect().y);
    expect((await y(3)) - (await y(0))).toBeCloseTo((320 * 96) / 72 + 20, 0);
    const mode = (name: string) =>
      page.locator(".statusbar__seg-btn").filter({ hasText: new RegExp("^" + name + "$") });
    await expect(mode("分页")).toHaveAttribute("aria-pressed", "true");
    await expect(mode("连页")).toHaveAttribute("aria-pressed", "false");
    await mode("连页").click();
    await expect(stage).not.toHaveAttribute("data-sheet-count");
    await mode("分页").click();
    await button(page, "显示比例").click();
    await page.getByRole("menuitem", { name: "125%", exact: true }).click();
    await expect.poll(async () => (await y(3)) - (await y(0))).toBeCloseTo(1.25 * ((320 * 96) / 72 + 20), 0);
    await button(page, "显示100%").click();
    await tab(page, "页面");
    await button(page, "标尺").click();
    await expect(ruler).toHaveAttribute("data-ruler-aligned", "true");
    await info.attach("paged.png", { body: await page.screenshot(), contentType: "image/png" });
    expect(await read()).toEqual(initial);
    const left = ruler.getByRole("button", { name: "调整左页边距" });
    const rect = (await left.boundingBox())!;
    const x = rect.x + rect.width / 2,
      mid = rect.y + rect.height / 2;
    await page.mouse.move(x, mid);
    await page.mouse.down();
    await page.mouse.move(x + 24, mid, { steps: 8 });
    await page.mouse.up();
    await expect.poll(async () => (await read()).revision).toBe(initial.revision + 1);
    const after = await read();
    if (after.payload.kind !== "document") throw Error();
    expect(after.payload.data.pageSetup!.marginLeft).toBeGreaterThan(36);
    await tab(page, "开始");
    await button(page, "撤销").click();
    await expect.poll(async () => (await read()).payload).toEqual(initial.payload);
    const editor = slot(1).locator(".block-row__content");
    await editor.fill("长段落重排".repeat(115));
    await expect(editor).toBeFocused();
    await expect.poll(async () => Number(await stage.getAttribute("data-sheet-count"))).toBeGreaterThan(2);
    await expect(slot(3)).not.toHaveAttribute("data-sheet", "2");
    await editor.fill("进度正常");
    await waitForPersistedText(request, file.artifactId, "进度正常");
    await expect(stage).toHaveAttribute("data-sheet-count", "2");
    const last = slot(5).locator(".block-row__content");
    await last.click();
    await page.keyboard.press("End");
    await page.keyboard.insertText("已完成");
    await waitForPersistedText(request, file.artifactId, "已完成");
    const edited = await read();
    await page.reload();
    await expect(stage).toHaveAttribute("data-layout-mode", "paged");
    await expect(ruler).toBeVisible();
    await expect(last).toContainText("已完成");
    await tab(page, "视图");
    await button(page, "Web版式").click();
    await expect(ruler).toHaveCount(0);
    await expect(stage).not.toHaveAttribute("data-sheet-count");
    await tab(page, "页面");
    await expect(button(page, "标尺")).toBeDisabled();
    await tab(page, "视图");
    await button(page, "连页视图").click();
    await expect(stage).toHaveAttribute("data-layout-mode", "page");
    await expect(stage.locator(".editable-pages")).toHaveCount(0);
    expect(await read()).toEqual(edited);
    for (const modeName of ["分页视图", "连页视图", "Web版式", "显示比例", "显示100%"]) {
      checkedControl("文档", "视图", modeName);
    }
    checkedControl("文档", "页面", "标尺");
    checkedGuard("文档", "页面", "标尺");
  } finally {
    await deleteFixture(request, file);
  }
});
for (const layout of ["two", "three", "left", "right"] as const)
  test("可编辑分页保留多栏阅读顺序 " + layout, async ({ page, request }) => {
    const file = await createDocumentFixture(request, "分栏");
    try {
      const read = await prepare(request, file.artifactId, layout, 40),
        before = await read();
      await openDocument(page, file.artifactId);
      await tab(page, "视图");
      await button(page, "分页视图").click();
      const stage = page.locator(".block-editor__stage");
      await expect(stage).toHaveAttribute("data-layout-mode", "paged");
      const rows = stage.locator("[data-virtual-block-id]");
      await expect(rows).toHaveCount(40);
      await expect(rows.nth(3)).toHaveAttribute("data-sheet", "2");
      const check = async () =>
        rows.evaluateAll((items) => {
          const rects = items.map((el) => el.getBoundingClientRect());
          const lefts = new Set(rects.map((r) => Math.round(r.left)));
          const overlap = rects.some((a, i) =>
            rects
              .slice(i + 1)
              .some(
                (b) =>
                  Math.min(a.right, b.right) - Math.max(a.left, b.left) > 1 &&
                  Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > 1,
              ),
          );
          return [lefts.size, overlap];
        });
      await expect.poll(check).toEqual([layout === "three" ? 3 : 2, false]);
      if (layout === "left")
        await test.info().attach("columns.png", { body: await page.screenshot(), contentType: "image/png" });
      await rows.last().scrollIntoViewIfNeeded();
      await expect(rows.last().locator(".block-row__content")).toHaveText("事项 39");
      await expect.poll(check).toEqual([layout === "three" ? 3 : 2, false]);
      expect(await read()).toEqual(before);
      await rows.last().locator(".block-row__content").fill("最后一项");
      await waitForPersistedText(request, file.artifactId, "最后一项");
      await expect(rows.last().locator(".block-row__content")).toBeFocused();
      checkedControl("文档", "视图", "分页视图");
    } finally {
      await deleteFixture(request, file);
    }
  });

test("审阅面板关闭时，导航跟随远端新增、解决、重新打开及读取中断恢复", async ({
  page,
  browser,
  request,
}, info) => {
  const file = await createDocumentFixture(request, "协同批注");
  const id = file.artifactId;
  const other = await browser.newPage();
  try {
    await openDocument(page, id);
    await page.locator(".block-row__content").first().fill("合作审阅示例");
    await waitForPersistedText(request, id, "合作审阅示例");
    const snapshot = async () => (await request.get(base + id + "/snapshot")).json();
    const before = await snapshot();
    await tab(page, "审阅");
    const next = button(page, "下一条");
    await expect(next).toBeDisabled();
    await expect(panel(page)).not.toBeVisible();
    await openDocument(other, id);
    await select(other.locator(".block-row__content").first(), 0, 2);
    await other.getByRole("button", { name: "审阅", exact: true }).click();
    await panel(other).getByPlaceholder("评论内容，可使用 @用户ID").fill("外部新增");
    await panel(other).getByRole("button", { name: "添加评论", exact: true }).click();
    const thread = panel(other).locator("[data-review-thread-id]").filter({ hasText: "外部新增" });
    await expect(thread).toBeVisible();
    await expect(next).toBeEnabled();
    await expect(panel(page)).not.toBeVisible();
    await next.click();
    await expect(panel(page).locator('[aria-current="location"]')).toContainText("外部新增");
    await info.attach("review-state.png", { body: await page.screenshot(), contentType: "image/png" });
    await panel(page).getByRole("button", { name: "关闭", exact: true }).click();
    await expect(next).toBeEnabled();
    await thread.getByRole("button", { name: "解决", exact: true }).click();
    await expect(next).toBeDisabled();
    await thread.getByRole("button", { name: "重新打开", exact: true }).click();
    await expect(next).toBeEnabled();
    const url = "**/api/artifacts/" + id + "/reviews";
    await page.route(url, (route) => route.abort());
    await expect(next).toBeDisabled();
    await page.unroute(url);
    await expect(next).toBeEnabled();
    await expect(panel(page)).not.toBeVisible();
    expect(await snapshot()).toEqual(before);
    checkedControl("文档", "审阅", "下一条");
    checkedGuard("文档", "审阅", "下一条");
  } finally {
    await other.close();
    await deleteFixture(request, file);
  }
});

for (const layout of ["single", "left", "right"] as const) {
  test(layout + " 分页编辑从段落设置切换与下段同页，撤销、重做、重开保持排版", async ({ page, request }) => {
    const file = await createDocumentFixture(request, "分页标题");
    try {
      const read = await prepare(request, file.artifactId, layout, 40);
      const initial = await read();
      await openDocument(page, file.artifactId);
      await tab(page, "视图");
      await button(page, "分页视图").click();
      const slots = page.locator(".block-editor__stage[data-layout-mode=paged] [data-virtual-block-id]");
      await expect(slots).toHaveCount(40);
      await expect(slots.nth(3)).toHaveAttribute("data-sheet", "2");
      const positions = () => slots.evaluateAll(rows =>
        rows.map(el => el.getAttribute("data-sheet") + "/" + (el as HTMLElement).style.getPropertyValue("--slot-left")));
      const original = await positions();
      // Use the first natural boundary after the explicit break at slot 3.
      const i = original.findIndex((pos, n) => n > 3 && pos !== original[n + 1] && n + 1 < original.length);
      expect(i).toBeGreaterThan(3);
      const editor = slots.nth(i).locator(".block-row__content");
      await editor.scrollIntoViewIfNeeded();
      await tab(page, "开始");
      await select(editor, 0, 2);
      await button(page, "段落设置").click();
      const panel = page.getByRole("dialog", { name: "段落", exact: true });
      await panel.getByRole("tab", { name: "换行和分页", exact: true }).click();
      await panel.getByLabel("与下段同页", { exact: true }).check();
      await panel.getByRole("button", { name: "确定", exact: true }).click();
      const pair = async () => (await positions()).slice(i, i + 2);
      const moved = [original[i + 1], original[i + 1]];
      await expect.poll(pair).toEqual(moved);
      await expect.poll(async () => (await read()).revision).toBe(initial.revision + 1);
      const applied = await read();
      if (applied.payload.kind !== "document") throw Error();
      expect(applied.payload.data.blocks.find(b => b.id === "report-" + i)?.presentation.keepNext).toBe(true);
      await button(page, "撤销").click();
      await expect.poll(pair).toEqual(original.slice(i, i + 2));
      await expect.poll(async () => (await read()).payload).toEqual(initial.payload);
      await button(page, "重做").click();
      await expect.poll(pair).toEqual(moved);
      await expect.poll(async () => (await read()).payload).toEqual(applied.payload);
      await page.reload();
      await expect.poll(pair).toEqual(moved);
      await expect(slots.nth(3)).toHaveAttribute("data-sheet", "2");
      await editor.click();
      await expect(editor).toBeFocused();
      await expect(editor).toHaveText("事项 " + i);
      checkedControl("文档", "开始 · 换行和分页", "与下段同页");
    } finally { await deleteFixture(request, file); }
  });
}
