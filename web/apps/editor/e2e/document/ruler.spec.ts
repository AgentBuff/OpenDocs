import { expect, test, type Locator, type Page } from "@playwright/test";
import { setup, select, sample } from "../support/formattedDocument.js";
import { checkedControl } from "../support/toolbarChecks.js";

const types = [
  "左对齐式制表位",
  "小数点对齐式制表位",
  "居中对齐式制表位",
  "右对齐式制表位",
];
const check = (label: string, area = "页面 · 标尺") =>
  checkedControl("文档", area, label);
const tab = (page: Page, name: string) =>
  page.getByRole("tab", { name, exact: true }).click();
const tool = (page: Page, name: string) =>
  page
    .locator(".doc-ribbon__card")
    .getByRole("button", { name, exact: true })
    .click();

async function open(page: Page) {
  await tab(page, "视图");
  await tool(page, "分页视图");
  await tab(page, "页面");
  const ruler = page.getByRole("region", { name: "文档标尺" });
  if (!(await ruler.isVisible())) await tool(page, "标尺");
  await expect(ruler).toHaveAttribute("data-ruler-aligned", "true");
  await expect(ruler.locator(".ruler-y__sheet").first()).toBeAttached();
  return ruler;
}
async function center(el: Locator) {
  const b = (await el.boundingBox())!;
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 };
}
async function drag(
  page: Page,
  el: Locator,
  dx: number,
  dy: number,
  cancel = false,
) {
  const { x, y } = await center(el);
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + dx, y + dy, { steps: 6 });
  await expect(page.locator(".doc-ruler__hud")).toBeVisible();
  if (cancel) await page.keyboard.press("Escape");
  await page.mouse.up();
}
async function typeAt(page: Page, lane: Locator, x: number) {
  const b = (await lane.boundingBox())!;
  await page.mouse.click(b.x + x, b.y + 9);
}
test("横尺四种制表位的菜单、实际定位、拖动、撤销、拖出删除与缩放", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    await select(t.body, 0, Array.from(sample).length);
    await t.transact(() => page.keyboard.insertText("名\tA\t73.45\tBC\tDE"));
    const ruler = await open(page);
    const lane = ruler.locator(".ruler-tabs");
    const stops = lane.locator("button");
    const button = ruler.getByRole("button", {
      name: "制表位类型",
      exact: true,
    });
    await t.body.click();
    await button.click();
    const menu = ruler.getByRole("menu");
    await expect(menu.getByRole("menuitemradio")).toHaveText(types);
    await page.keyboard.press("Escape");
    await expect(menu).toBeHidden();
    check("制表位类型");
    const align = ["left", "decimal", "center", "right"];
    for (const [i, name] of types.entries()) {
      await button.click();
      await menu.getByRole("menuitemradio", { name, exact: true }).click();
      await expect(button).toHaveAttribute("title", new RegExp(name));
      const result = await t.transact(() => typeAt(page, lane, 80 + i * 112));
      const stop = result.model.blocks[0].presentation.tabStops![i];
      expect(stop.align).toBe(align[i]);
      expect(Math.abs(stop.positionTwips / 15 - 80 - i * 112)).toBeLessThan(
        1.1,
      );
      await expect(stops).toHaveCount(i + 1);
      check(name, "标尺 · 制表位类型");
    }
    const positions = async () =>
      t.body.evaluate((el) => {
        const get = (value: string) => {
          const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
          while (w.nextNode()) {
            const at = w.currentNode.textContent!.indexOf(value);
            if (at < 0) continue;
            const r = document.createRange();
            r.setStart(w.currentNode, at);
            r.setEnd(w.currentNode, at + value.length);
            return r.getBoundingClientRect();
          }
          throw Error(value);
        };
        const mid = get("BC");
        return [get("A").x, get(".").x, mid.x + mid.width / 2, get("DE").right];
      });
    const checkMarks = async () => {
      const xs = await positions();
      const actual = await stops.evaluateAll((list) =>
        list.map((el) => {
          const r = el.getBoundingClientRect();
          return r.left + r.width / 2;
        }),
      );
      expect(actual).toHaveLength(4);
      for (const [i, x] of xs.entries())
        expect(Math.abs(x - actual[i])).toBeLessThan(1.1);
    };
    await checkMarks();
    await button.click();
    await info.attach("ruler.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    await page.keyboard.press("Escape");
    const before = await t.read();
    await drag(page, stops.nth(1), 30, 0, true);
    expect(await t.read()).toEqual(before);
    const moved = await t.transact(() => drag(page, stops.nth(1), 32, 0));
    const position = (v: typeof moved) =>
      v.model.blocks[0].presentation.tabStops![1].positionTwips;
    expect(position(moved) - position(before)).toBe(480);
    await checkMarks();
    await tab(page, "开始");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
    expect((await t.transact(() => t.button("重做").click())).model).toEqual(
      moved.model,
    );
    await tab(page, "视图");
    await tool(page, "显示比例");
    await page.getByRole("menuitem", { name: "125%", exact: true }).click();
    await expect
      .poll(async () =>
        Math.round(
          (await center(stops.nth(1))).x - (await lane.boundingBox())!.x,
        ),
      )
      .toBe(Math.round((position(moved) / 15) * 1.25));
    await checkMarks();
    const zoomed = await t.transact(() => drag(page, stops.nth(1), -40, 0));
    expect(position(zoomed)).toBe(position(before));
    await page.reload();
    await expect(stops).toHaveCount(4);
    await checkMarks();
    const removed = await t.transact(() => drag(page, stops.nth(1), 1, 42));
    expect(
      removed.model.blocks[0].presentation.tabStops!.map((s) => s.align),
    ).toEqual(["left", "center", "right"]);
    expect(removed.content.text).toBe(before.content.text);
  } finally {
    await t.remove();
  }
});

test("纵尺对齐分页边缘，拖动上下页边距、滚动、取消和撤销", async ({
  page,
  request,
}, info) => {
  const t = await setup(page, request);
  try {
    const ruler = await open(page);
    const sheet = ruler.locator(".ruler-y__sheet").first();
    const paper = page.locator(".editable-pages > div").first();
    const top = sheet.getByRole("button", { name: "调整上页边距" });
    const bottom = sheet.getByRole("button", { name: "调整下页边距" });
    const surface = page.locator(".editor__surface");
    const checkEdges = async () => {
      const corner = (await ruler.locator(".ruler-sidebar").boundingBox())!;
      const viewport = (await surface.boundingBox())!;
      expect(Math.abs(corner.y - viewport.y)).toBeLessThan(1);
      expect(Math.abs(corner.x - viewport.x)).toBeLessThan(1);
      const actual = (await paper.boundingBox())!;
      const ticks = (await sheet.boundingBox())!;
      expect(Math.abs(ticks.y - actual.y)).toBeLessThan(1);
      expect(Math.abs(ticks.height - actual.height)).toBeLessThan(1);
    };
    await checkEdges();
    const before = await t.read();
    await drag(page, top, 0, 33, true);
    expect(await t.read()).toEqual(before);
    const first = await t.transact(() => drag(page, top, 0, 38));
    const old = before.model.pageSetup?.marginTop ?? 72;
    expect(first.model.pageSetup!.marginTop).toBeGreaterThan(old + 26);
    expect(first.model.pageSetup!.marginTop).toBeLessThan(old + 31);
    expect(
      Math.abs(
        (await center(top)).y -
          (await paper.boundingBox())!.y -
          (first.model.pageSetup!.marginTop * 4) / 3,
      ),
    ).toBeLessThan(1);
    check("调整上页边距");
    await surface.evaluate((el) => (el.scrollTop = el.scrollHeight));
    await expect
      .poll(async () =>
        Math.abs(
          (await center(bottom)).y -
            ((await paper.boundingBox())!.y +
              (await paper.boundingBox())!.height -
              (first.model.pageSetup!.marginBottom * 4) / 3),
        ),
      )
      .toBeLessThan(1);
    await checkEdges();
    await info.attach("ruler-scroll.png", {
      body: await page.screenshot(),
      contentType: "image/png",
    });
    const second = await t.transact(() => drag(page, bottom, 0, -38));
    expect(second.model.pageSetup!.marginBottom).toBeGreaterThan(
      first.model.pageSetup!.marginBottom + 26,
    );
    expect(second.model.pageSetup!.marginTop).toBe(
      first.model.pageSetup!.marginTop,
    );
    expect(second.content).toEqual(before.content);
    check("调整下页边距");
    await tab(page, "开始");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      first.model,
    );
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
  } finally {
    await t.remove();
  }
});

test("横尺调整左右边距与三种缩进，反向选中两段统一设置制表位并可撤销", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    await select(t.body, 3, 3);
    await t.transact(() => page.keyboard.press("Enter"));
    const ruler = await open(page);
    const rows = page.locator(".block-row__content");
    await expect(rows).toHaveCount(2);
    const handle = (name: string) =>
      ruler.getByRole("button", { name, exact: true });
    for (const [name, field, delta] of [
      ["调整左页边距", "marginLeft", 22],
      ["调整右页边距", "marginRight", -22],
    ] as const) {
      const initial = await t.read();
      const after = await t.transact(() => drag(page, handle(name), delta, 0));
      expect(after.model.pageSetup![field]).toBeGreaterThan(
        initial.model.pageSetup?.[field] ?? 72,
      );
      check(name);
    }
    const both = async () => {
      await rows.first().focus();
      await rows.evaluateAll((els) => {
        const text = (i: number) =>
          document.createTreeWalker(els[i], NodeFilter.SHOW_TEXT).nextNode()!;
        window.getSelection()!.setBaseAndExtent(text(1), 1, text(0), 0);
        document.dispatchEvent(new Event("selectionchange"));
      });
    };
    for (const [name, field, delta] of [
      ["首行缩进", "firstLineIndent", 24],
      ["左缩进", "indentStart", 24],
      ["右缩进", "indentEnd", -24],
    ] as const) {
      await both();
      const after = await t.transact(() => drag(page, handle(name), delta, 0));
      for (const b of after.model.blocks)
        expect(b.presentation[field]).toBeGreaterThan(0);
      check(name);
    }
    await both();
    const before = await t.read();
    const after = await t.transact(() =>
      typeAt(page, ruler.locator(".ruler-tabs"), 120),
    );
    for (const b of after.model.blocks)
      expect(b.presentation.tabStops).toEqual(
        after.model.blocks[0].presentation.tabStops,
      );
    expect(after.model.blocks[0].presentation.tabStops).toHaveLength(1);
    await tab(page, "开始");
    expect((await t.transact(() => t.button("撤销").click())).model).toEqual(
      before.model,
    );
  } finally {
    await t.remove();
  }
});

test("键盘选择制表位类型，方向键微调位置和 Delete 清除后对话框同步", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const ruler = await open(page);
    await t.body.click();
    const picker = ruler.getByRole("button", {
      name: "制表位类型",
      exact: true,
    });
    await picker.press("Enter");
    await page.keyboard.press("ArrowDown");
    await page.keyboard.press("Enter");
    await expect(picker).toHaveAttribute("title", /小数点/);
    const first = await t.transact(() =>
      typeAt(page, ruler.locator(".ruler-tabs"), 150),
    );
    const stop = ruler.locator(".ruler-tabs__stop");
    const initial = first.model.blocks[0].presentation.tabStops![0];
    expect(initial.align).toBe("decimal");
    const changed = await t.transact(() => stop.press("ArrowRight"));
    expect(
      changed.model.blocks[0].presentation.tabStops![0].positionTwips,
    ).toBe(initial.positionTwips + 20);
    await tab(page, "开始");
    await t.button("段落设置").click();
    await page.getByRole("button", { name: "制表位", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "制表位" });
    await expect(dialog.locator("li")).toContainText("小数点对齐");
    await dialog.getByRole("button", { name: "取消" }).click();
    const cleared = await t.transact(() => stop.press("Delete"));
    expect(cleared.model.blocks[0].presentation.tabStops).toBeUndefined();
    await expect(stop).toHaveCount(0);
    expect(cleared.content.text).toBe(sample);
  } finally {
    await t.remove();
  }
});

test("手动分页后纵尺在每张纸重新归零，跨页及变焦保持对齐", async ({
  page,
  request,
}) => {
  const t = await setup(page, request);
  try {
    const ruler = await open(page);
    await select(t.body, 1, 1);
    const after = await t.transact(() =>
      page.keyboard.press("ControlOrMeta+Enter"),
    );
    const pages = page.locator(".editable-pages > div");
    await expect(pages).toHaveCount(2);
    const surface = page.locator(".editor__surface");
    const checkBoundary = async () => {
      await pages.last().evaluate((el) => {
        const host = el.closest(".editor__surface")!;
        host.scrollTop +=
          el.getBoundingClientRect().top -
          host.getBoundingClientRect().top -
          host.clientHeight / 2;
      });
      await expect(ruler.locator(".ruler-y__sheet")).toHaveCount(2);
      for (const i of [0, 1]) {
        const strip = ruler.locator(".ruler-y__sheet").nth(i);
        await expect(strip).toHaveAttribute("data-sheet", String(i + 1));
        await expect
          .poll(async () =>
            Math.abs(
              (await strip.boundingBox())!.y -
                (await pages.nth(i).boundingBox())!.y,
            ),
          )
          .toBeLessThan(1);
        const zero = strip.locator("small").filter({ hasText: /^0$/ });
        const marker = strip.getByRole("button", { name: "调整上页边距" });
        expect(
          Math.abs((await center(zero)).y - (await center(marker)).y),
        ).toBeLessThan(2);
      }
    };
    await checkBoundary();
    await tab(page, "视图");
    await tool(page, "显示比例");
    await page.getByRole("menuitem", { name: "125%", exact: true }).click();
    await checkBoundary();
    await surface.evaluate((el) => (el.scrollTop = el.scrollHeight));
    await expect(ruler.locator(".ruler-y__sheet")).toHaveCount(1);
    await expect(ruler.locator(".ruler-y__sheet")).toHaveAttribute(
      "data-sheet",
      "2",
    );
    expect(await t.read()).toEqual(after);
  } finally {
    await t.remove();
  }
});
