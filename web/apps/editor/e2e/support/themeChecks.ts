import { expect, type Locator, type Page } from "@playwright/test";
import { checkedControl } from "./toolbarChecks.js";

export const themeCycle = [
  ["纯净白", "深邃黑", "office-dark"],
  ["深邃黑", "柔光暖", "office-soft"],
  ["柔光暖", "纯净白", "office-light"],
] as const;

const triggerButton = (page: Page, label: string) =>
  page.getByRole("button", { name: "选择配色（当前为" + label + "）", exact: true });

export async function expectTheme(page: Page, label: string, id: string) {
  await expect(page.locator("html")).toHaveAttribute("data-oo-theme", id);
  await expect(triggerButton(page, label)).toBeVisible();
}

export async function checkHeaderThemes(page: Page, editor: string, surface?: Locator) {
  const background = () => surface!.evaluate(el => getComputedStyle(el).backgroundColor);
  const light = surface && await background();
  const palette = page.getByRole("menu", { name: "选择配色", exact: true });
  const option = (name: string) => palette.getByRole("menuitemradio", { name, exact: true });
  for (const [current, next, id] of themeCycle) {
    const trigger = triggerButton(page, current);
    await trigger.press("Enter");
    await expect(palette.getByRole("menuitemradio", { checked: true })).toHaveCount(1);
    await expect(option(current)).toBeChecked();
    await expect(option(current)).toBeFocused();
    if (id === "office-soft") {
      await page.keyboard.press("End");
      await expect(option(next)).toBeFocused();
      await page.keyboard.press("Enter");
    } else {
      await option(next).click();
    }
    await expect(palette).toBeHidden();
    await expectTheme(page, next, id);
    if (id === "office-soft") await expect(triggerButton(page, next)).toBeFocused();
    if (surface && id === "office-dark") await expect.poll(background).not.toBe(light);
    if (surface && id === "office-light") await expect.poll(background).toBe(light);
    if (editor === "文档" && id === "office-soft") {
      await page.reload();
      await expectTheme(page, next, id);
    }
    checkedControl(editor, "顶栏 · 主题外观", next);
  }
  checkedControl(editor, "顶栏", "选择配色（当前为纯净白）");
}
