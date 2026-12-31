import { expect, test } from "@playwright/test";
import { deleteFixture } from "../support/fixtures.js";

for (const width of [900, 1280, 1680]) {
  test(`ribbon stays within two rows and menus remain reachable at ${width}px`, async ({ page, request }) => {
    const response = await request.post("http://127.0.0.1:8788/api/artifacts", {
      data: { kind: "spreadsheet", title: "E2E toolbar layout" },
    });
    expect(response.ok()).toBeTruthy();
    const { id } = await response.json() as { id: string };
    try {
      await page.setViewportSize({ width, height: 800 });
      await page.goto(`/?doc=${id}`);
      await page.locator("[data-cell='0:0']").click();
      for (const tab of ["开始", "插入", "数据"]) {
        await page.getByRole("tab", { name: tab, exact: true }).click();
        const ribbon = page.getByRole("toolbar", { name: tab, exact: true });
        const geometry = await ribbon.evaluate(element => {
          const box = element.getBoundingClientRect();
          const buttons = Array.from(element.querySelectorAll("button")).filter(button => button.getClientRects().length > 0);
          return {
            height: Math.round(box.height),
            overflow: element.scrollWidth > element.clientWidth,
            inlineInputs: element.querySelectorAll("input, select").length,
            clipped: buttons.filter(button => { const b = button.getBoundingClientRect(); return b.top < box.top || b.bottom > box.bottom; }).map(button => button.title || button.textContent?.trim()),
            overlapping: buttons.some((button, index) => buttons.slice(index + 1).some(other => {
              const a = button.getBoundingClientRect(), b = other.getBoundingClientRect();
              return Math.min(a.right, b.right) - Math.max(a.left, b.left) > 1 && Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > 1;
            })),
          };
        });
        expect(geometry.clipped).toEqual([]);
        expect(geometry.overlapping).toBe(false);
        expect(geometry.height).toBe(72);
        if (width >= 1280) expect(geometry.overflow).toBe(false);
        if (tab === "数据") {
          expect(geometry.inlineInputs).toBe(0);
          for (const [menuButton, sampleItem] of [
            ["筛选选项", "按条件筛选当前列…"],
            ["重复项", "高亮重复项"],
            ["数据验证", "管理验证规则…"],
            ["分组", "创建行分组"],
            ["数据工具", "分类汇总…"],
          ] as const) {
            await ribbon.getByRole("button", { name: menuButton, exact: true }).click();
            await expect(page.getByRole("menuitem", { name: sampleItem, exact: true })).toBeVisible();
            const list = page.locator(".ssr__optionlist:visible");
            expect(await list.evaluate(element => element.scrollHeight <= element.clientHeight)).toBe(true);
            await expect(list.getByRole("menuitem", { name: sampleItem, exact: true })).toBeInViewport({ ratio: 1 });
            await page.keyboard.press("Escape");
          }
          if (width >= 1280) {
            await page.getByRole("button", { name: "工具栏切换" }).click();
            await page.getByRole("menuitem", { name: "简约工具栏", exact: true }).click();
            const simpleData = page.getByRole("toolbar", { name: "数据", exact: true });
            await expect(simpleData).toBeVisible();
            const simpleGeom = await simpleData.evaluate(element => {
              const box = element.getBoundingClientRect();
              const buttons = Array.from(element.querySelectorAll("button")).filter(button => button.getClientRects().length > 0);
              return {
                height: Math.round(box.height),
                overflow: element.scrollWidth > element.clientWidth,
                clipped: buttons.filter(button => { const b = button.getBoundingClientRect(); return b.top < box.top || b.bottom > box.bottom; }).map(button => button.title || button.textContent?.trim()),
                overlapping: buttons.some((button, index) => buttons.slice(index + 1).some(other => {
                  const a = button.getBoundingClientRect(), b = other.getBoundingClientRect();
                  return Math.min(a.right, b.right) - Math.max(a.left, b.left) > 1 && Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) > 1;
                })),
              };
            });
            expect(simpleGeom.height).toBe(44);
            expect(simpleGeom.overflow).toBe(false);
            expect(simpleGeom.clipped).toEqual([]);
            expect(simpleGeom.overlapping).toBe(false);
            await page.getByRole("button", { name: "工具栏切换" }).click();
            await page.getByRole("menuitem", { name: "经典工具栏", exact: true }).click();
          }
        } else {
          await ribbon.getByRole("button", { name: tab === "开始" ? "插入" : "行列", exact: true }).click();
          await expect(page.getByRole("menuitem", { name: "在右侧插入列", exact: true })).toBeVisible();
          const list = page.locator(".ssr__optionlist:visible");
          await expect(list.getByRole("menuitem")).toHaveCount(10);
          expect(await list.evaluate(element => element.scrollHeight <= element.clientHeight)).toBe(true);
          await expect(list.getByRole("menuitem", { name: "删除所选列" })).toBeInViewport({ ratio: 1 });
          await page.keyboard.press("Escape");
        }
        await page.screenshot({ path: `test-results/toolbar-${width}-${tab}.png` });
      }
      await page.getByRole("tab", { name: "开始", exact: true }).click();
      await page.getByTitle("填充颜色", { exact: true }).click();
      await page.getByRole("option", { name: "#165dff", exact: true }).click();
      await expect(page.getByRole("option", { name: "#165dff", exact: true })).toBeHidden();
      await expect(page.getByTitle("填充颜色", { exact: true }).locator(".ssr__color-indicator")).toHaveCSS("background-color", "rgb(22, 93, 255)");
    } finally {
      await deleteFixture(request, { artifactId: id, revision: 1 });
    }
  });
}
