import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import {
  createDocumentFixture,
  openDocument,
  deleteFixture,
} from "../support/fixtures.js";
import {
  expect,
  test,
  type Page,
  type Locator,
  type TestInfo,
} from "@playwright/test";
import { setup } from "../support/formattedDocument.js";
import { checkedControl, checkedGuard } from "../support/toolbarChecks.js";

const area = "转换与图片";
const tab = (page: Page, name: string) =>
  page.getByRole("tab", { name, exact: true }).click();
const btn = (container: Locator, name: string) =>
  container.getByRole("button", { name, exact: true });
const click = (page: Page, name: string) =>
  btn(page.locator(".doc-ribbon__card"), name).click();
const workspace = (page: Page) => page.locator("main.editor__surface");
const panel = (page: Page) =>
  page.getByRole("complementary", { name: "个性装扮" });
const shot = async (page: Page, info: TestInfo, name: string) =>
  info.attach(name + ".png", {
    body: await page.screenshot({ animations: "disabled" }),
    contentType: "image/png",
  });
const background = (locator: Locator) =>
  locator.evaluate((e) => getComputedStyle(e).backgroundImage);

test("智能反色只改变阅读配色，保留图像、原色、打印和文档版本", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    await doc.commit(() => doc.button("字体颜色").click());
    await doc.commit(() => doc.button("文字高亮").click());
    const buffer = Buffer.from(
      await page.evaluate(() => {
        const canvas = document.createElement("canvas");
        canvas.width = 360;
        canvas.height = 104;
        const ctx = canvas.getContext("2d")!;
        ["#265eab", "#418fbc", "#f9c673", "#f08a59", "#aa4558"].forEach(
          (color, i) => {
            ctx.fillStyle = color;
            ctx.fillRect(i * 72, 0, 72, 104);
          },
        );
        return canvas.toDataURL().split(",")[1]!;
      }),
      "base64",
    );
    await doc.transact(async () => {
      await doc.body.click();
      await tab(page, "插入");
      const chooser = page.waitForEvent("filechooser");
      await click(page, "图片");
      await page.getByRole("menuitem", { name: "从本地上传图片" }).click();
      await (
        await chooser
      ).setFiles({ name: "色卡.png", mimeType: "image/png", buffer });
    });
    const before = await doc.read();
    const paper = page.locator(".block-editor__page").first();
    const ink = paper.locator('span[style*="--doc-ink"]').first();
    const picture = paper.locator("img").first();
    await expect(picture).toBeVisible();
    // Rounded corners expose the paper. Compare the opaque interior of all five bars.
    const swatches = async () => {
      const box = (await picture.boundingBox())!;
      return page.screenshot({
        clip: {
          x: box.x + 12,
          y: box.y + 12,
          width: box.width - 24,
          height: box.height - 24,
        },
      });
    };
    const original = await swatches();
    const colors = () =>
      ink.evaluate((e) => [
        getComputedStyle(e).color,
        getComputedStyle(e).backgroundColor,
      ]);
    const initial = await colors();
    const baseColor = await paper.evaluate(
      (e) => getComputedStyle(e).backgroundColor,
    );
    await tab(page, "视图");
    const button = page.getByRole("button", { name: "智能反色" });
    await expect(button).toHaveAttribute("aria-pressed", "false");
    await button.click();
    await expect(button).toHaveAttribute("aria-pressed", "true");
    await expect(paper).toHaveCSS("background-color", "rgb(24, 24, 27)");
    await expect(
      page.getByRole("button", { name: "主题外观：纯净白" }),
    ).toBeVisible();
    const dark = await colors();
    expect(dark[0]).not.toBe(initial[0]);
    expect(dark[1]).not.toBe(initial[1]);
    expect((await swatches()).equals(original)).toBe(true);
    await shot(page, info, "invert");
    await page.emulateMedia({ media: "print" });
    expect(await colors()).toEqual(initial);
    await expect(paper).not.toHaveCSS("background-color", "rgb(24, 24, 27)");
    await page.emulateMedia({ media: "screen" });
    await page.reload();
    await expect(paper).toHaveCSS("background-color", "rgb(24, 24, 27)");
    await tab(page, "视图");
    for (const label of ["Web版式", "分页视图", "连页视图"]) {
      await click(page, label);
      await expect(paper).toHaveCSS("background-color", "rgb(24, 24, 27)");
      expect(await colors()).toEqual(dark);
    }
    await button.click();
    await expect(paper).toHaveCSS("background-color", baseColor);
    expect(await colors()).toEqual(initial);
    expect(await doc.read()).toEqual(before);
    checkedControl("文档", "视图", "智能反色");
  } finally {
    await doc.remove();
  }
});

test("快捷背景、全部背景、侧栏逐张显示并可恢复默认", async ({
  page,
  request,
}, info) => {
  test.setTimeout(150000);
  const doc = await setup(page, request);
  try {
    const before = await doc.read();
    const surface = workspace(page);
    const check = async (item: Locator, name: string, source: string) => {
      const image = await background(item.locator(".doc-art__image"));
      await item.click();
      if (name === "默认")
        await expect(surface).toHaveCSS("background-image", "none");
      else {
        expect(image).not.toBe("none");
        expect(await background(surface)).toContain(image);
      }
      checkedControl("文档", source, name);
    };
    await tab(page, area);
    for (const name of ["云岭初晴", "春樱烂漫", "星河漫游"]) {
      const label = "快捷背景 · " + name;
      await check(btn(page.locator(".doc-ribbon__card"), label), label, area);
    }
    await click(page, "个性装扮");
    const side = panel(page);
    const names = await side
      .locator(".doc-art")
      .evaluateAll((items) =>
        items.map((el) => el.getAttribute("aria-label")!),
      );
    expect(names).toHaveLength(60);
    expect(new Set(names).size).toBe(60);
    const images = await side
      .locator(".doc-art__image")
      .evaluateAll(async (items) =>
        Promise.all(
          items.map(async (el) => {
            const css = getComputedStyle(el).backgroundImage;
            if (css.startsWith("url(")) {
              const image = new Image();
              image.src = css.slice(5, -2);
              await image.decode();
              if (!image.naturalWidth) throw Error("背景无法解码");
            }
            return css;
          }),
        ),
      );
    expect(new Set(images).size).toBe(60);
    for (const name of names) {
      const item = btn(side, name);
      await check(item, name, "个性装扮");
      await expect(item).toHaveAttribute("aria-pressed", "true");
      await expect(side.getByText("使用中")).toHaveCount(1);
      if (name === "云岭初晴") await shot(page, info, "decorations");
    }
    await btn(side, "关闭个性装扮").click();
    await expect(side).toBeHidden();
    checkedControl("文档", "个性装扮", "关闭个性装扮");
    const dialog = page.getByRole("dialog", { name: "全部背景" });
    for (const name of names) {
      await click(page, "全部背景");
      await expect(dialog).toBeVisible();
      if (name === "默认") await shot(page, info, "quick-art");
      await check(btn(dialog, name), name, area + " · 全部背景");
      await expect(dialog).toBeHidden();
    }
    checkedControl("文档", area, "全部背景");
    expect(await doc.read()).toEqual(before);
  } finally {
    await doc.remove();
  }
});

test("只读窗口中调节透明度，刷新保留，窄屏可用且不打印背景", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    const before = await doc.read();
    await tab(page, "审阅");
    await click(page, "限制编辑");
    await page
      .getByRole("dialog", { name: "限制编辑" })
      .getByRole("button", { name: "仅本窗口只读" })
      .click();
    await tab(page, area);
    await click(page, "个性装扮");
    const side = panel(page),
      surface = workspace(page);
    const slider = side.getByRole("slider"),
      stepper = side.getByRole("spinbutton");
    for (const [input, label] of [
      [slider, "背景透明度"],
      [stepper, "背景透明度百分比"],
    ] as const) {
      await expect(input).toBeDisabled();
      await input.click({ force: true });
      await expect(input).toHaveValue("0");
      await expect(surface).toHaveCSS("background-image", "none");
      checkedGuard("文档", "个性装扮", label);
    }
    await btn(side, "云岭初晴").click();
    await expect(slider).toBeEnabled();
    await slider.press("End");
    await expect(stepper).toHaveValue("100");
    const faded = await background(surface);
    await slider.press("Home");
    await expect(stepper).toHaveValue("0");
    expect(await background(surface)).not.toBe(faded);
    checkedControl("文档", "个性装扮", "背景透明度");
    await stepper.fill("36");
    await stepper.press("ArrowUp");
    await expect(slider).toHaveValue("37");
    const image = await background(surface);
    await page.reload();
    await expect(surface).toHaveAttribute("data-doc-background", "ridge-0");
    expect(await background(surface)).toBe(image);
    await tab(page, area);
    await click(page, "个性装扮");
    await expect(stepper).toHaveValue("37");
    checkedControl("文档", "个性装扮", "背景透明度百分比");
    await page.setViewportSize({ width: 390, height: 844 });
    await expect(stepper).toBeInViewport();
    await expect(btn(side, "默认")).toBeInViewport();
    await shot(page, info, "art-phone");
    await page.keyboard.press("Escape");
    await expect(side).toBeHidden();
    await page.emulateMedia({ media: "print" });
    await expect(surface).toHaveCSS("background-image", "none");
    expect(await doc.read()).toEqual(before);
  } finally {
    await doc.remove();
  }
});

test("界面偏好即时预览，取消恢复，确定沿用到新文档", async ({
  page,
  request,
}, info) => {
  const doc = await setup(page, request);
  try {
    const before = await doc.read();
    const prefs = page.getByRole("dialog", { name: "偏好设置" });
    const mark = (name: string) => checkedControl("文档", "偏好设置", name);
    const stage = page.locator(".block-editor__stage");
    const open = async () => {
      await tab(page, "视图");
      await click(page, "偏好设置");
      await expect(prefs).toBeVisible();
    };
    await open();
    const ruler = prefs.getByLabel("显示页面水平和垂直标尺");
    await expect(ruler).toBeDisabled();
    await ruler.click({ force: true });
    await expect(ruler).not.toBeChecked();
    await expect(page.locator(".doc-ruler")).toHaveCount(0);
    checkedGuard("文档", "偏好设置", "显示页面水平和垂直标尺");
    for (const [name, selector] of [
      ["简约工具栏（单栏）", ".editor__toolbar-bar"],
      ["隐藏", "[aria-label=展开工具栏]"],
      ["专业工具栏（双栏）", ".doc-ribbon__card"],
    ] as const) {
      await btn(prefs, name).click();
      await expect(page.locator(selector)).toBeVisible();
      mark(name);
    }
    for (const [name, mode] of [
      ["Web版式", "wide"],
      ["连页视图", "page"],
      ["分页视图", "paged"],
    ]) {
      await btn(prefs, name).click();
      await expect(stage).toHaveAttribute("data-layout-mode", mode);
      mark(name);
    }
    await ruler.check();
    await expect(page.locator(".doc-ruler")).toBeVisible();
    mark("显示页面水平和垂直标尺");
    const markdown = prefs.getByLabel("启用 Markdown 快捷输入");
    await markdown.uncheck();
    await expect(markdown).not.toBeChecked();
    await prefs.getByRole("radio", { name: "柔光暖" }).click();
    await btn(prefs, "纸张底纹 · 护眼绿").click();
    await shot(page, info, "preferences");
    await btn(prefs, "取消").click();
    await expect(stage).toHaveAttribute("data-layout-mode", "page");
    await expect(page.locator("html")).toHaveAttribute(
      "data-oo-theme",
      "office-light",
    );
    await expect(page.locator(".doc-ruler")).toHaveCount(0);
    expect(await doc.read()).toEqual(before);
    mark("取消");
    await open();
    await expect(markdown).toBeChecked();
    await btn(prefs, "Web版式").click();
    await page.keyboard.press("Escape");
    await expect(stage).toHaveAttribute("data-layout-mode", "page");
    await open();
    await btn(prefs, "隐藏").click();
    await btn(prefs, "关闭").click();
    await expect(page.locator(".doc-ribbon__card")).toBeVisible();
    mark("关闭");
    await open();
    await markdown.uncheck();
    await btn(prefs, "分页视图").click();
    await ruler.check();
    await btn(prefs, "确定").click();
    await expect(prefs).toBeHidden();
    const other = await createDocumentFixture(request, "偏好继承");
    try {
      await openDocument(page, other.artifactId);
      await expect(stage).toHaveAttribute("data-layout-mode", "paged");
      await expect(page.locator(".doc-ruler")).toBeVisible();
      await open();
      await expect(markdown).not.toBeChecked();
      mark("启用 Markdown 快捷输入");
      mark("确定");
    } finally {
      await deleteFixture(request, other);
    }
    expect(await doc.read()).toEqual(before);
  } finally {
    await doc.remove();
  }
});

test("偏好底纹仅在确定时提交一次，切换只读后拦截", async ({
  page,
  request,
}) => {
  const doc = await setup(page, request);
  try {
    const prefs = page.getByRole("dialog", { name: "偏好设置" });
    const colors = [
      ["护眼绿", "#EDF7EE"],
      ["羊皮纸", "#FAF4E4"],
      ["晴空蓝", "#EEF5FC"],
      ["晨曦粉", "#FDF2F5"],
      ["柔米黄", "#FEFBE8"],
      ["极简灰", "#F3F5F8"],
      ["暗夜纸", "#1E2430"],
      ["纯净白", "#FFFFFF"],
    ];
    await tab(page, "视图");
    for (const [name, color] of colors) {
      const label = "纸张底纹 · " + name;
      const initial = await doc.read();
      await click(page, "偏好设置");
      await btn(prefs, label).click();
      await expect(btn(prefs, label)).toHaveAttribute("aria-pressed", "true");
      expect(await doc.read()).toEqual(initial);
      const saved = await doc.transact(() => btn(prefs, "确定").click());
      expect(saved.model.pageSemantics.appearance?.shading ?? "#FFFFFF").toBe(
        color,
      );
      checkedControl("文档", "偏好设置", label);
    }
    await tab(page, "审阅");
    await click(page, "限制编辑");
    await page
      .getByRole("dialog", { name: "限制编辑" })
      .getByRole("button", { name: "仅本窗口只读" })
      .click();
    const before = await doc.read();
    await tab(page, "视图");
    await click(page, "偏好设置");
    for (const [name] of colors) {
      const label = "纸张底纹 · " + name;
      const button = btn(prefs, label);
      await expect(button).toBeDisabled();
      await button.click({ force: true });
    }
    await btn(prefs, "确定").click();
    await expect(prefs).toBeHidden();
    expect(await doc.read()).toEqual(before);
    for (const [name] of colors)
      checkedGuard("文档", "偏好设置", "纸张底纹 · " + name);
  } finally {
    await doc.remove();
  }
});

test("两位编辑者的阅读背景互不影响，协作者更新底纹时不能覆盖新版", async ({
  page,
  browser,
  request,
}, info) => {
  const doc = await setup(page, request);
  const writer = await fixtureMember("appearance-" + crypto.randomUUID());
  const other = await browser.newPage({
    ...actorSession(actorHeaders(writer)),
  });
  try {
    expect(
      (
        await request.put(doc.url + "/collaborators/" + writer, {
          data: { role: "editor" },
        })
      ).ok(),
    ).toBe(true);
    await openDocument(other, doc.url.split("/").at(-1)!);
    const first = page.locator(".block-editor__page").first(),
      second = other.locator(".block-editor__page").first();
    const before = await doc.read();
    await tab(page, area);
    await click(page, "快捷背景 · 春樱烂漫");
    await tab(page, "视图");
    await click(page, "智能反色");
    await expect(first).toHaveCSS("background-color", "rgb(24, 24, 27)");
    await expect(workspace(page)).toHaveAttribute(
      "data-doc-background",
      "bloom-0",
    );
    await expect(second).not.toHaveCSS("background-color", "rgb(24, 24, 27)");
    await expect(workspace(other)).toHaveCSS("background-image", "none");
    expect(await doc.read()).toEqual(before);
    await click(page, "偏好设置");
    const prefs = page.getByRole("dialog", { name: "偏好设置" });
    await btn(prefs, "纸张底纹 · 羊皮纸").click();
    await tab(other, "页面");
    await click(other, "页面底纹");
    await other.getByRole("menuitem", { name: "护眼绿", exact: true }).click();
    await expect(second).toHaveCSS("background-color", "rgb(237, 247, 238)");
    await expect(prefs.getByRole("alert")).toContainText("当前底纹为 护眼绿");
    await expect(btn(prefs, "确定")).toBeDisabled();
    await btn(prefs, "确定").click({ force: true });
    await expect(prefs).toBeVisible();
    const remote = await doc.read();
    expect(remote.revision).toBe(before.revision + 1);
    expect(remote.model.pageSemantics.appearance?.shading).toBe("#EDF7EE");
    checkedGuard("文档", "偏好设置", "确定");
    await shot(page, info, "conflict");
    await btn(prefs, "纸张底纹 · 晴空蓝").click();
    await expect(prefs.getByRole("alert")).toHaveCount(0);
    await doc.transact(() => btn(prefs, "确定").click());
    await expect(second).toHaveCSS("background-color", "rgb(238, 245, 252)");
    await expect(first).toHaveCSS("background-color", "rgb(24, 24, 27)");
    await click(page, "智能反色");
    await expect(first).toHaveCSS("background-color", "rgb(238, 245, 252)");
    checkedControl("文档", "偏好设置", "确定");
    await expect(workspace(other)).toHaveCSS("background-image", "none");
  } finally {
    await other.close();
    await doc.remove();
  }
});

test("本地存储写入失败时阅读偏好仅本次可用", async ({ page, request }) => {
  const doc = await setup(page, request);
  try {
    const before = await doc.read();
    await page.evaluate(() => {
      const write = Storage.prototype.setItem;
      Storage.prototype.setItem = function (key, value) {
        if (key === "agentbuff.docs.readingAppearance")
          throw new DOMException("Storage unavailable", "QuotaExceededError");
        return write.call(this, key, value);
      };
    });
    await tab(page, area);
    await click(page, "个性装扮");
    await btn(panel(page), "春樱烂漫").click();
    await expect(panel(page).getByText("仅本次生效")).toBeVisible();
    await expect(workspace(page)).toHaveAttribute(
      "data-doc-background",
      "bloom-0",
    );
    await page.reload();
    await expect(workspace(page)).toHaveCSS("background-image", "none");
    expect(await doc.read()).toEqual(before);
  } finally {
    await doc.remove();
  }
});
