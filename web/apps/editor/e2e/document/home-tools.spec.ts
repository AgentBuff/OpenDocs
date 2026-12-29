import { expect, test, type APIRequestContext, type Page } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture, openDocument, waitForPersistedText } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

const sample = "前中国A1后";
const check = (label: string) => checkedControl("文档", "开始", label);
async function setup(page: Page, request: APIRequestContext) {
  const file = await createDocumentFixture(request, "开始栏工具验证");
  const url = "http://127.0.0.1:8788/api/artifacts/" + file.artifactId + "/snapshot";
  const body = page.locator(".block-row__content").first();
  const bar = page.locator(".doc-ribbon__card");
  const button = (name: string) => bar.getByRole("button", { name, exact: true });
  const menu = async (name: string, option: string | RegExp) => {
    await button(name).click();
    await page.getByRole("menuitem", { name: option, exact: true }).click();
  };
  const read = async () => {
    const { artifact } = await (await request.get(url)).json() as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw new Error("文档类型不匹配");
    return { revision: artifact.revision, blocks: artifact.payload.data.blocks, root: artifact.payload.data.root };
  };
  const remove = () => deleteFixture(request, file);
  try {
    await openDocument(page, file.artifactId);
    await body.click();
    await page.keyboard.insertText(sample);
    await waitForPersistedText(request, file.artifactId, sample);
    const before = await read();
    const commit = async (action: () => Promise<unknown>) => {
      const revision = (await read()).revision;
      await action();
      await expect.poll(async () => (await read()).revision).toBe(revision + 1);
      return (await read()).blocks;
    };
    return { body, button, menu, read, before, commit, remove };
  } catch (reason) { await remove(); throw reason; }
}

test("开始栏查找定位后，用快捷工具检查字数与插件纠错面板，均不写入文档", async ({ page, request }) => {
  const { button, menu, read, before, remove } = await setup(page, request);
  try {
    await button("查找").click();
    await page.getByRole("searchbox", { name: "查找内容" }).fill("中国");
    await expect(page.locator(".document-find output")).toHaveText("1/1");
    await expect.poll(() => page.evaluate(() => {
      const highlights = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights;
      return Array.from(highlights.get("oo-search-hit-current") ?? [], range => range.toString());
    })).toEqual(["中国"]);
    await expect(page.getByRole("searchbox", { name: "查找内容" })).toBeFocused();
    for (const name of ["下一个匹配","上一个匹配"]) {
      await page.getByRole("button", { name }).click();
      await expect.poll(() => page.evaluate(() => String(window.getSelection()))).toBe("中国");
    }
    await page.getByRole("button", { name: "关闭查找" }).click();
    check("查找");
    await menu("快捷工具", "字数统计");
    const stats = page.getByRole("dialog", { name: "字数统计详情" });
    await expect(stats.locator("dt", {hasText:"字符数（计空格）"}).locator("..").locator("dd")).toHaveText("2/6");
    await page.keyboard.press("Escape");
    await expect(stats).toBeHidden();
    check("快捷工具");
    await menu("插件", /^智能纠错/);
    await expect(page.locator('aside[aria-label="智能纠错"]')).toBeVisible();
    await menu("插件", /^智能纠错/);
    await expect(page.locator('aside[aria-label="智能纠错"]')).toHaveCount(0);
    expect(await read()).toEqual(before);
    check("插件");
  } finally { await remove(); }
});

test("开始栏切换简约、隐藏，刷新后恢复专业模式，保持正文和版本", async ({page, request}) => {
  const { button, body, before, read, remove } = await setup(page, request);
  try {
    const switcher = page.getByRole("button", { name: "工具栏切换" });
    await switcher.click();
    await page.getByRole("menuitem", { name: "简约工具栏" }).click();
    const compact = page.getByRole("toolbar", { name:"文档工具栏" });
    await expect(compact).toBeVisible();
    await switcher.click();
    await page.getByRole("menuitem", { name: "隐藏工具栏" }).click();
    await page.reload();
    await expect(body).toHaveText(sample);
    await expect(compact).toHaveCount(0);
    await page.getByRole("button", { name: "展开工具栏" }).click();
    await expect(button("字体设置")).toBeVisible();
    await page.reload();
    await expect(button("字体设置")).toBeVisible();
    expect(await read()).toEqual(before);
    check("工具栏切换");
  } finally { await remove(); }
});

test("开始栏快捷插入待办，全文调整只修改正文段落，操作各可撤销", async ({page, request}) => {
  const {button, menu, commit, before, remove} = await setup(page, request);
  try {
    const inserted = await commit(() => menu("插入菜单","待办事项"));
    expect(inserted).toHaveLength(2);
    expect(inserted[1].kind.type).toBe("todo");
    expect(inserted[0].content?.text).toBe(sample);
    check("插入菜单");
    const formatted = await commit(() => menu("全文调整","段落首行缩进两字符"));
    expect(formatted[0].presentation.firstLineIndent).toBe(2);
    expect(formatted[1]).toEqual(inserted[1]);
    expect(await commit(() => button("撤销").click())).toEqual(inserted);
    expect(await commit(() => button("撤销").click())).toEqual(before.blocks);
    check("全文调整");
  } finally { await remove(); }
});

test("拼音指南的括号注音和带圈转换只应用于选区并可撤销", async ({page, request}) => {
  const {body, button, menu, commit, before, remove} = await setup(page, request);
  try {
    for (const [start, label, result] of [[1, "括号注音（写入正文）", "前中(zhōng)国(guó)A1后"], [3, "带圈字符（1→① / A→Ⓐ）","前中国Ⓐ①后"]] as const) {
      await body.evaluate((el,start) => {
        const text = document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
        window.getSelection()!.setBaseAndExtent(text, start, text, start + 2);
        document.dispatchEvent(new Event("selectionchange"));
      }, start);
      const blocks = await commit(() => menu("拼音指南",label));
      expect(blocks[0].content?.text).toBe(result);
      await expect(body).toHaveText(result);
      expect(await commit(() => button("撤销").click())).toEqual(before.blocks);
    }
    check("拼音指南");
  } finally { await remove(); }
});

test("开始栏打印与 PDF 转换均提交同一份分页内容给浏览器，不触发真实打印", async ({page, request}) => {
  await page.addInitScript(() => {
    window.print = () => {
      const papers = document.querySelectorAll(".document-preview-print .document-preview__paper");
      document.documentElement.dataset.previewPages = String(papers.length);
      document.documentElement.dataset.printedText = Array.from(papers).map(el => el.querySelector(".document-preview__slice")?.textContent).join("");
    };
  });
  const { button, menu, read, before, remove } = await setup(page, request);
  try {
    for (const title of ["打印","PDF转换"]) {
      await expect(page.getByRole("dialog", { name: "分页预览" })).toBeHidden();
      await page.evaluate(() => { delete document.documentElement.dataset.printedText; });
      if (title === "打印") await button(title).click();
      else await menu(title, "文档转 PDF（打印另存）");
      await expect(page.getByRole("dialog",{name:"分页预览"}).locator(".document-preview__paper").first()).toContainText(sample);
      await expect(page.locator("html")).toHaveAttribute("data-printed-text", new RegExp(sample));
      await expect(page.locator("html")).toHaveAttribute("data-preview-pages","1");
      await page.getByRole("dialog", {name:"分页预览"}).getByRole("button", {name:"关闭",exact:true}).click();
      if (title === "PDF转换") checkedControl("文档", "PDF 转换", "文档转 PDF（打印另存）");
      check(title);
    }
    expect(await read()).toEqual(before);
  } finally { await remove(); }
});

for (const fromMenu of [false, true]) test((fromMenu ? "PDF 转换" : "生成图片") + "下载可解码的长图，正文区域有可见文字像素且文件不变", async ({page, request}, info) => {
  const {button, menu, read, before, remove} = await setup(page, request);
  try {
    const label = "生成高清长图 (.png)";
    const [download] = await Promise.all([page.waitForEvent("download"), fromMenu ? menu("PDF转换", label) : button("生成图片").click()]);
    expect(download.suggestedFilename()).toMatch(/长图\.png$/);
    const path = info.outputPath("home.png");
    await download.saveAs(path);
    const bytes = await readFile(path);
    expect(bytes.subarray(0,8).toString("hex")).toBe("89504e470d0a1a0a");
    const result = await page.evaluate(async encoded => {
      const img = new Image();
      img.src = "data:image/png;base64," + encoded;
      await img.decode();
      const canvas = document.createElement("canvas");
      canvas.width = img.width;
      canvas.height = img.height;
      const ctx = canvas.getContext("2d")!;
      ctx.drawImage(img,0,0);
      const data = ctx.getImageData(100,100,img.width-200,img.height-100).data;
      let ink = 0;
      for (let i=0; i<data.length; i+=4) if (data[i] < 100 && data[i+3] > 200) ink++;
      return { width:img.width, ink };
    }, bytes.toString("base64"));
    expect(result.width).toBe(1588);
    expect(result.ink).toBeGreaterThan(100);
    expect(await read()).toEqual(before);
    if (fromMenu) checkedControl("文档", "PDF 转换", label);
    else check("生成图片");
  } finally { await remove(); }
});

test("PDF 转换菜单导出四种文档，核对正文与源文档版本", async ({ page, request }) => {
  const { menu, read, before, remove } = await setup(page, request);
  try {
    for (const [label, ext] of [
      ["导出 Word (.docx)", "docx"], ["导出 Markdown (.md)", "md"], ["导出网页 (.html)", "html"], ["导出纯文本 (.txt)", "txt"],
    ]) {
      const [file] = await Promise.all([page.waitForEvent("download"), menu("PDF转换", label)]);
      expect(file.suggestedFilename()).toMatch(new RegExp("\\." + ext + "$"));
      const buffer = await readFile(await file.path());
      if (ext === "docx") {
        const api = "http://127.0.0.1:8788/api/artifacts/";
        const imported = await request.post(api + "import", { multipart: { file: {
          name: "格式转换.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer,
        } } });
        expect(imported.ok(), await imported.text()).toBeTruthy();
        const copy = await imported.json() as { id: string };
        try {
          const { artifact } = await (await request.get(api + copy.id + "/snapshot")).json() as SnapshotEnvelope;
          if (artifact.payload.kind !== "document") throw new Error("文档类型错误");
          expect(artifact.payload.data.blocks[0]!.content!.text).toBe(sample);
        } finally { await deleteFixture(request, { artifactId: copy.id, revision: 1 }); }
      } else {
        const text = buffer.toString("utf8");
        expect(text).toContain(sample);
        if (ext === "html") expect(text).toMatch(/<body[ >]/i);
      }
      checkedControl("文档", "PDF 转换", label);
    }
    expect(await read()).toEqual(before);
  } finally { await remove(); }
});

for (const area of ["开始", "效率工具"]) {
  const checkedPlugin = (name: string) => checkedControl("文档", area === "开始" ? "插件" : "效率工具 · 插件", name);

  test(area+"栏插件逐项插入简历、签名、倒计时和公式，单步撤销还原正文", async ({ page, request }) => {
    const { menu, button, before, commit, remove } = await setup(page, request);
    try {
      for (const [name, typeId, raw] of [
        ["电子签名", "oo.signature", { strokes: [] }],
        ["里程碑倒计时", "oo.countdown", { targetDate: expect.stringMatching(/^\d{4}-\d\d-\d\d$/) }],
        ["LaTeX 数学公式", "oo.formula", { latex: expect.stringContaining("sqrt") }],
        ["简历助手", "resume", {}],
      ] as const) {
        await page.getByRole("tab", {name:area,exact:true}).click();
        const blocks = await commit(() => menu("插件", name));
        expect(blocks[0]).toEqual(before.blocks[0]);
        if (typeId === "resume") {
          expect(blocks[1].content?.text).toContain("个人简历");
          expect(blocks.some(b => b.content?.text === "教育背景" || b.content?.text === "工作经历")).toBe(true);
        } else {
          expect(blocks[1].data).toMatchObject({ type: "extension", data: { typeId, raw } });
        }
        await page.getByRole("tab", {name:"开始",exact:true}).click();
        expect(await commit(() => button("撤销").click())).toEqual(before.blocks);
        checkedPlugin(name);
      }
    } finally { await remove(); }
  });

  test(area+"插件菜单切换智能纠错和 Markdown 偏好，普通文字不触发标题转换", async ({ page, request }) => {
    const { menu, body, read, before, remove } = await setup(page, request);
    try {
      await page.getByRole("tab", { name:area, exact:true }).click();
      const proofread = "智能纠错（0 处建议）";
      await menu("插件", proofread);
      const drawer = page.locator('aside[aria-label="智能纠错"]');
      await expect(drawer).toBeVisible();
      await menu("插件", proofread);
      await expect(drawer).toHaveCount(0);
      checkedPlugin(proofread);
      const markdown = "Markdown（已启用）";
      await menu("插件", markdown);
      await page.reload();
      await expect(body).toHaveText(sample);
      await page.locator(".doc-ribbon__card").getByRole("button", { name: "插件", exact: true }).click();
      await expect(page.getByRole("menuitem", { name: "Markdown（已关闭）" })).toBeVisible();
      await page.keyboard.press("Escape");
      expect(await read()).toEqual(before);
      await body.fill("#");
      await page.keyboard.press("Space");
      await expect.poll(async () => (await read()).blocks[0].content?.text.trim()).toBe("#");
      expect((await read()).blocks[0].kind.type).toBe("paragraph");
      checkedPlugin(markdown);
    } finally { await remove(); }
  });

}

for (const direct of ["插件", "效率工具", "效率工具 · 插件"]) test(direct + "翻译通过模拟服务检查请求、结果显示和译文插入", async ({ page, request }) => {
  const queries: string[] = [];
  await page.route("**/api/translate", route => {
    const { text } = route.request().postDataJSON();
    queries.push(text);
    return route.fulfill({ json: { translatedText: text === "早上好" ? "Good morning" : "Example", detectedSourceLang: "zh" } });
  });
  const { menu, button, before, commit, remove } = await setup(page, request);
  try {
    if (direct !== "插件") await page.getByRole("tab", { name: "效率工具", exact: true }).click();
    if (direct === "效率工具") await button("智能翻译").click();
    else await menu("插件", "智能翻译");
    const drawer = page.getByRole("complementary", { name: "智能翻译" });
    await drawer.getByRole("textbox", { name: "翻译原文" }).fill("早上好");
    expect(queries).toEqual([]);
    await drawer.getByRole("button", { name: "翻译原文", exact: true }).click();
    await expect(drawer.getByLabel("译文结果")).toHaveValue("Good morning");
    expect(queries).toEqual(["早上好"]);
    const translated = await commit(() => drawer.getByRole("button", { name: "在下方插入译文" }).click());
    expect(translated[0]).toEqual(before.blocks[0]);
    expect(translated[1].content?.text).toContain("Good morning");
    if (direct) await page.getByRole("tab", { name: "开始", exact: true }).click();
    expect(await commit(() => button("撤销").click())).toEqual(before.blocks);
    checkedControl("文档", direct, "智能翻译");
  } finally { await remove(); }
});

for (const direct of ["插件", "效率工具 · 插件", "效率工具", "转换与图片"]) test(direct + "图片转文档本地识别测试字样，校对后插入及撤销", async ({ page, request }) => {
  test.setTimeout(90000);
  const { menu, button, read, before, commit, remove } = await setup(page, request);
  try {
    if (direct !== "插件") await page.getByRole("tab", { name: direct.split(" · ")[0], exact: true }).click();
    if (direct.endsWith("插件")) await menu("插件", "图片转文档 (OCR)");
    else await button("图片转文档").click();
    const dialog = page.getByRole("dialog", { name: "图片转文档" });
    const encoded = await page.evaluate(() => {
      const canvas = document.createElement("canvas");
      canvas.width = 1050;
      canvas.height = 210;
      const ctx = canvas.getContext("2d")!;
      ctx.fillStyle = "#fff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.font = "80px Arial, sans-serif";
      ctx.fillStyle = "#000";
      ctx.fillText("LOCAL DOCS 2026", 72, 136);
      return canvas.toDataURL("image/png").split(",")[1];
    });
    const [picker] = await Promise.all([page.waitForEvent("filechooser"), dialog.getByRole("button", { name: "选择图片文件" }).click()]);
    await picker.setFiles({ name: "test.png", mimeType: "image/png", buffer: Buffer.from(encoded, "base64") });
    const result = dialog.getByRole("textbox");
    await expect(result).toHaveValue(/LOCAL\s*DOCS\s*2026/i, { timeout: 60000 });
    expect(await read()).toEqual(before);
    await result.fill("LOCAL DOCS 2026 校对稿");
    const blocks = await commit(() => dialog.getByRole("button", { name: "插入到文档" }).click());
    expect(blocks[1].content?.text).toBe("LOCAL DOCS 2026 校对稿");
    if (direct) await page.getByRole("tab", { name: "开始", exact: true }).click();
    expect(await commit(() => button("撤销").click())).toEqual(before.blocks);
    checkedControl("文档", direct, direct.endsWith("插件") ? "图片转文档 (OCR)" : "图片转文档");
  } finally { await remove(); }
});

for (const mode of ["专业", "简约"]) {
  for (const [input, kind, attrs] of [
    ["# ", "heading", { kind: { level: 1 } }],
    ["## ", "heading", { kind: { level: 2 } }],
    ["### ", "heading", { kind: { level: 3 } }],
    ["#### ", "heading", { kind: { level: 4 } }],
    ["##### ", "heading", { kind: { level: 5 } }],
    ["###### ", "heading", { kind: { level: 6 } }],
    ["[x] ", "todo", { data: { type: "todo", data: { checked: true } } }],
    ["- ", "paragraph", { presentation: { list: { kind: "bullet" } } }],
    ["1. ", "paragraph", { presentation: { list: { kind: "ordered" } } }],
    ["[] ", "todo", {}], ["> ", "quote", {}], ["!! ", "callout", {}],
  ] as const) {
    test(mode + "工具栏 Markdown 输入 " + input + "后继续输入并重开", async ({ page, request }) => {
      const { body, read, remove } = await setup(page, request);
      try {
        if (mode === "简约") {
          await page.getByRole("button", { name: "工具栏切换" }).click();
          await page.getByRole("menuitem", { name: "简约工具栏" }).click();
          await expect(page.locator(".editor__toolbar-bar")).toBeVisible();
        }
        await body.fill("");
        await page.keyboard.type(input);
        await page.keyboard.insertText("标题🙂正文");
        await expect.poll(async () => (await read()).blocks[0].content?.text).toBe("标题🙂正文");
        const snapshot = await read();
        expect(snapshot.blocks[0].kind.type).toBe(kind);
        expect(snapshot.blocks[0]).toMatchObject(attrs);
        await page.reload();
        await expect(body).toHaveText("标题🙂正文");
        expect(await read()).toEqual(snapshot);
      } finally { await remove(); }
    });
  }
  test(mode + "工具栏 Markdown 行内标记只格式化目标词，后续输入恢复正常", async ({ page, request }) => {
    const { body, read, remove } = await setup(page, request);
    try {
      if (mode === "简约") {
        await page.getByRole("button", { name: "工具栏切换" }).click();
        await page.getByRole("menuitem", { name: "简约工具栏" }).click();
        await expect(page.locator(".editor__toolbar-bar")).toBeVisible();
      }
      for (const [token, key] of [["**", "bold"], ["*", "italic"], ["~~", "strikethrough"]] as const) {
        await body.fill("");
        await page.keyboard.type("A" + token);
        await page.keyboard.insertText("中🙂");
        await page.keyboard.type(token + "Z");
        // Different marks produce identical plain text. Wait for the intended style too.
        await expect.poll(async () => {
          const content = (await read()).blocks[0].content;
          return [content?.text, content?.runs.map(run => [run.start, run.end, run.style[key]])];
        }).toEqual(["A中🙂Z", [[0, 1, false], [1, 3, true], [3, 4, false]]]);
        await expect(body.locator(token === "**" ? "strong" : token === "*" ? "em" : "s")).toHaveText("中🙂");
      }
    } finally { await remove(); }
  });
}

for (const mode of ["专业", "简约"]) {
  for (const [input, kind] of [["---", "divider"], ["```ts", "code"]] as const) {
    test(mode + "工具栏 Markdown 回车转换 " + kind + " 后直接输入并重开", async ({ page, request }) => {
      const { body, read, remove } = await setup(page, request);
      try {
        if (mode === "简约") {
          await page.getByRole("button", { name: "工具栏切换" }).click();
          await page.getByRole("menuitem", { name: "简约工具栏" }).click();
        }
        await body.fill("");
        await page.keyboard.type(input);
        await page.keyboard.press("Enter");
        const target = kind === "divider" ? page.locator(".block-row--paragraph .block-row__content").first() : page.locator(".code-block textarea");
        await expect(target).toBeFocused();
        const next = kind === "divider" ? "下一段🙂" : 'const city = "北京";';
        await page.keyboard.insertText(next);
        if (kind === "divider") await expect(target).toHaveText(next);
        else await expect(target).toHaveValue(next);
        const ordered = (snapshot: Awaited<ReturnType<typeof read>>) =>
          snapshot.root.map(id => snapshot.blocks.find(block => block.id === id)!);
        await expect.poll(async () => ordered(await read())[kind === "divider" ? 1 : 0]?.content?.text).toBe(next);
        const saved = await read();
        expect(ordered(saved).map(b => b.kind.type)).toEqual(kind === "divider" ? ["divider", "paragraph"] : ["code"]);
        if (kind === "code") expect(ordered(saved)[0].data).toMatchObject({ type: "code", data: { language: "typescript" } });
        await page.reload();
        if (kind === "code") await expect(target).toHaveValue(next);
        else await expect(target).toHaveText(next);
        expect(await read()).toEqual(saved);
      } finally { await remove(); }
    });
  }
}

for (const [input, kind] of [["---", "divider"], ["```ts", "code"]] as const) {
  test("Markdown 回车转换 " + kind + " 单步撤销恢复标记，重做还原结构", async ({ page, request }) => {
    const { body, read, remove, button } = await setup(page, request);
    try {
      await body.fill("");
      await page.keyboard.type(input);
      await expect.poll(async () => (await read()).blocks[0].content?.text).toBe(input);
      const original = await read();
      await page.keyboard.press("Enter");
      await expect.poll(async () => (await read()).revision).toBe(original.revision + 1);
      const converted = await read();
      expect(converted.blocks.some(b => b.kind.type === kind)).toBe(true);
      await button("撤销").click();
      await expect.poll(async () => (await read()).blocks).toEqual(original.blocks);
      await expect(body).toHaveText(input);
      await button("重做").click();
      await expect.poll(async () => (await read()).blocks).toEqual(converted.blocks);
      expect((await read()).root).toEqual(converted.root);
    } finally { await remove(); }
  });
}

test("Markdown 等待中文输入法确认，取消组合不写入，结束后触发加粗", async ({ page, request }) => {
  const { body, read, remove } = await setup(page, request);
  try {
    await body.fill("");
    await page.keyboard.type("**");
    await expect.poll(async () => (await read()).blocks[0].content?.text).toBe("**");
    const before = await read();
    const ime = await page.context().newCDPSession(page);
    const compose = (text: string) => ime.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
    await compose("zhong");
    await expect(body).toHaveText("**zhong");
    await compose("");
    await expect(body).toHaveText("**");
    expect(await read()).toEqual(before);
    await compose("zhongwen");
    await ime.send("Input.insertText", { text: "中文" });
    await page.keyboard.type("**Z");
    await expect(body.locator("strong")).toHaveText("中文");
    await expect.poll(async () => (await read()).blocks[0].content?.text).toBe("中文Z");
    await page.reload();
    await expect(body.locator("strong")).toHaveText("中文");
    await expect(body).toHaveText("中文Z");
  } finally { await remove(); }
});

test("粘贴纯文本保留 Markdown 标记，不触发逐键输入的标题和加粗", async ({ page, request }) => {
  const { body, read, remove } = await setup(page, request);
  try {
    const plain = "# 原样保留 **春天**";
    await body.fill("");
    await page.context().grantPermissions(["clipboard-read", "clipboard-write"]);
    await page.evaluate(value => navigator.clipboard.writeText(value), plain);
    await page.keyboard.press("ControlOrMeta+v");
    await expect(body).toHaveText(plain);
    await page.keyboard.type("Z");
    await expect.poll(async () => (await read()).blocks[0].content?.text).toBe(plain + "Z");
    expect((await read()).blocks[0].kind.type).toBe("paragraph");
    await page.reload();
    await expect(body).toHaveText(plain + "Z");
    await expect(body.locator("strong")).toHaveCount(0);
  } finally { await remove(); }
});


test("翻译为新文档保留原件，副本单步撤销译文", async ({page,request}) => {
  await page.route("**/api/translate", route => route.fulfill({json:{translatedText:"Translated 🙂",detectedSourceLang:"zh"}}));
  const {button,before,read,remove} = await setup(page,request);
  let copy = "";
  try {
    await page.getByRole("tab",{name:"效率工具",exact:true}).click();
    await button("智能翻译").click();
    const created = page.waitForResponse(r => r.url().endsWith("/copy") && r.request().method() === "POST");
    await page.getByRole("button",{name:"生成译文新文档"}).click();
    const response = await created;
    expect(response.ok(),await response.text()).toBeTruthy();
    copy = (await response.json()).id;
    await expect(page.locator(".block-row__content").first()).toHaveText("Translated 🙂");
    expect(await read()).toEqual(before);
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    await button("撤销").click();
    await expect(page.locator(".block-row__content").first()).toHaveText(sample);
    expect(await read()).toEqual(before);
  } finally {
    if (copy) await request.delete("http://127.0.0.1:8788/api/artifacts/" + copy);
    await remove();
  }
});
