import { expect } from "@playwright/test";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";
import { board, button, canvas, item } from "./fixture.js";

const moves = ["移到顶层", "上移一层", "下移一层", "移到底层"];

for (const area of ["图形 · 图层与更多操作", "图形右键", "分区右键"]) {
  board(area + "按可见层级排序，检查边界和克隆、删除、样式及撤销", async ({ page, board: { read } }) => {
    const frame = area.startsWith("分区");
    const context = area.endsWith("右键");
    const props = page.getByRole("toolbar", { name: "对象属性浮窗" });
    const menu = page.getByRole("menu", { name: context ? "画布右键菜单" : "更多对象操作" });
    const mark = (name: string) => checkedControl("白板", area, name);
    const entry = (name: string) => menu.getByRole("menuitem", { name, exact: true });
    const open = async (id: string) => {
      const object = canvas(page).locator('[data-element-id="' + id + '"]').locator(frame ? ".wb-frame__label" : ".wb-shape-box");
      if (context) await object.click({ button: "right" });
      else {
        await object.click();
        await props.getByRole("button", { name: "更多操作" }).click();
      }
      await expect(menu).toBeVisible();
      if (context) await expect(menu).toBeInViewport({ ratio: 1 });
    };
    let revision = 1;
    const committed = async () => {
      await expect.poll(async () => (await read()).revision).toBe(++revision);
      return (await read()).elements;
    };
    await page.context().grantPermissions(["clipboard-write", "clipboard-read"]);
    for (let i = 0; i < 5; i++) {
      const position = { x: 210 + i * 225, y: 375 };
      if (frame) {
        await button(page, "分区 (F)").click();
        await item(page, "自定义尺寸…").click();
        const dialog = page.getByRole("dialog", { name: "自定义分区" });
        await dialog.getByLabel("宽度（像素）").fill("180");
        await dialog.getByLabel("高度（像素）").fill("140");
        await button(page, "在画布上放置").click();
        await canvas(page).click({ position });
      } else {
        await page.keyboard.press("r");
        await canvas(page).click({ position });
        await page.getByLabel("图形文字").blur();
      }
      const objects = await committed();
      if (!i) {
        await open(objects[0].id);
        for (const name of moves) {
          const action = entry(name);
          await expect(action).toBeDisabled();
          await action.evaluate(el => (el as HTMLButtonElement).click());
          await expect(menu).toBeVisible();
        }
        await page.keyboard.press("Escape");
        expect(await read()).toEqual({ revision, elements: objects });
        // Record guards only for the entries disabled in the captured inventory.
        for (const name of frame ? moves : moves.slice(0, 2)) checkedGuard("白板", area, name);
      }
    }
    await props.getByRole("button", { name: "填充颜色" }).click();
    await page.getByRole("option", { name: "填充 #ffd6e7" }).click();
    const original = await committed();
    const [a, b, c, d, e] = original;
    expect(e.attrs.fill).toBe("#ffd6e7");
    expect(c.attrs.fill).not.toBe(e.attrs.fill);
    const undo = async () => {
      await button(page, "撤销").click();
      expect(await committed()).toEqual(original);
      if (frame) await button(page, "适应屏幕").click();
    };
    const run = async (label: string) => {
      await open(c.id);
      await entry(label).click();
      await expect(menu).toBeHidden();
    };
    const orders = [[a, b, d, e, c], [a, b, d, c, e], [a, c, b, d, e], [c, a, b, d, e]];
    for (const [i, name] of moves.entries()) {
      await run(name);
      expect(await committed()).toEqual(orders[i]);
      if (i === 0 || i === 3) {
        await open(c.id);
        for (const [j, label] of moves.entries()) {
          if ((i === 0) === (j < 2)) await expect(entry(label)).toBeDisabled();
          else await expect(entry(label)).toBeEnabled();
        }
        await page.keyboard.press("Escape");
      }
      await undo();
      mark(name);
    }
    const checkCopy = async (name: string) => {
      await run(name);
      const copy = await committed();
      expect(copy.slice(0, 5)).toEqual(original);
      expect(copy).toHaveLength(6);
      const clone = copy[5];
      expect(copy.filter(el => el.id === clone.id)).toHaveLength(1);
      expect(clone).toMatchObject({ typeId: c.typeId, attrs: c.attrs, transform: { width: c.transform.width, height: c.transform.height } });
      expect(clone.transform.x).toBeGreaterThan(c.transform.x);
      await undo();
      mark(name);
    };
    await checkCopy(context ? "复制副本 ⌘D" : "复制副本 (⌘D)");
    const remove = async (name: string) => {
      await run(name);
      expect(await committed()).toEqual([a, b, d, e]);
      await undo();
      mark(name);
    };
    await remove(context ? "删除 Del" : "删除对象");
    if (!context) return;
    await run("复制 ⌘C");
    await checkCopy("粘贴 ⌘V");
    mark("复制 ⌘C");
    await open(e.id);
    await entry("复制样式 ⌘⌥C").click();
    await run("粘贴样式 ⌘⌥V");
    const styled = await committed();
    expect(styled[2]).toMatchObject({ id: c.id, transform: c.transform, attrs: { ...c.attrs, fill: e.attrs.fill } });
    expect(styled.filter(el => el.id !== c.id)).toEqual([a, b, d, e]);
    await undo();
    mark("复制样式 ⌘⌥C");
    mark("粘贴样式 ⌘⌥V");
    await run("锁定对象 ⌘⇧L");
    expect((await committed())[2].attrs.locked).toBe(true);
    await open(c.id);
    await expect(entry("删除 Del")).toBeDisabled();
    await page.keyboard.press("Escape");
    await undo();
    mark("锁定对象 ⌘⇧L");
    await remove("剪切 ⌘X");
  });
}

board("多选工具栏按对象边界计算六种对齐和两种等距，并按组撤销复制与删除", async ({ page, board: { read } }) => {
  const bar = page.getByRole("toolbar", { name: "多选属性工具栏" });
  let revision = 1;
  const committed = async () => {
    await expect.poll(async () => (await read()).revision).toBe(++revision);
    return (await read()).elements;
  };
  for (const [x, y, label] of [[280, 210, "矩形"], [560, 390, "五角星"], [1010, 510, "数据库"]] as const) {
    await button(page, "图形 (S)").click();
    await button(page, label).dragTo(canvas(page), { targetPosition: { x, y } });
    await committed();
  }
  const original = (await read()).elements;
  const apply = async (label: string) => {
    await page.keyboard.press("ControlOrMeta+a");
    await bar.getByTitle(label, { exact: true }).click();
    return committed();
  };
  const undo = async (label: string) => {
    await button(page, "撤销").click();
    expect(await committed()).toEqual(original);
    checkedControl("白板", "三对象多选", label);
  };
  for (const [axis, size, labels] of [
    ["x", "width", ["左对齐", "水平居中", "右对齐", "水平等距分布"]],
    ["y", "height", ["顶端对齐", "垂直居中", "底端对齐", "垂直等距分布"]],
  ] as const) {
    const [first, mid, last] = original.map(el => el.transform);
    const start = first[axis];
    const end = last[axis] + last[size];
    for (const [i, label] of labels.entries()) {
      const result = await apply(label);
      const expected = original.map(({ transform: t, ...element }, j) => {
        const position = i === 0 ? start : i === 1 ? (start + end - t[size]) / 2 : i === 2 ? end - t[size] :
          j === 1 ? Math.round((start + first[size] + last[axis] - mid[size]) / 2) : t[axis];
        return { ...element, transform: { ...t, [axis]: position } };
      });
      expect(result).toEqual(expected);
      await undo(label);
    }
  }
  const duplicate = "复制副本 (⌘D)";
  const copies = await apply(duplicate);
  expect(copies.slice(0, 3)).toEqual(original);
  expect(new Set(copies.map(el => el.id)).size).toBe(6);
  expect(copies.slice(3)).toMatchObject(original.map(({ typeId, attrs, transform }) => ({
    typeId, attrs, transform: { ...transform, x: transform.x + 28, y: transform.y + 28 },
  })));
  await undo(duplicate);
  const remove = "删除 (Delete)";
  expect(await apply(remove)).toEqual([]);
  await undo(remove);
});

board("画布右键菜单随窗口收缩，最后一项仍可滚动到并执行", async ({ page, board: { read } }) => {
  await page.keyboard.press("r");
  await canvas(page).click({ position: { x: 885, y: 375 } });
  await page.getByLabel("图形文字").blur();
  await expect.poll(async () => (await read()).revision).toBe(2);
  await canvas(page).locator(".wb-shape-box").click({ button: "right" });
  const menu = page.getByRole("menu", { name: "画布右键菜单" });
  await expect(menu).toBeInViewport({ ratio: 1 });
  await page.setViewportSize({ width: 680, height: 320 });
  await expect(menu).toBeInViewport({ ratio: 1 });
  expect(await menu.evaluate(node => node.scrollHeight > node.clientHeight)).toBe(true);
  await menu.getByRole("menuitem", { name: "删除 Del", exact: true }).click();
  await expect.poll(read).toEqual({ revision: 3, elements: [] });
});
