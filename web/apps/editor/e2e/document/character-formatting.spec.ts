import { actorHeaders, actorSession, fixtureMember } from "../support/officeIdentity.js";
import { expect, test } from "@playwright/test";
import { writeFile } from "node:fs/promises";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { deleteFixture } from "../support/fixtures.js";
import { checkedControl } from "../support/toolbarChecks.js";

import { api, sample, setup, select, expectUnderline } from "../support/formattedDocument.js";
const check = (label: string, area = "开始") => checkedControl("文档", area, label);
const namedSizes: Record<string,number> = {
  初号:42, 小初:36, 一号:26, 小一:24, 二号:22, 小二:18, 三号:16, 小三:15, 四号:14, 小四:12, 五号:10.5, 小五:9,
};
const sizeNames = [...Object.keys(namedSizes), ...[8,9,10,10.5,11,12,14,15,16,18,20,22,24,26,28,32,36,42,48,72].map(String),"默认字号"];
const sizeValue = (label: string) => namedSizes[label] ?? Number(label);
const canonical = (size: number) => Object.keys(namedSizes).find(label => namedSizes[label]===size) ?? String(size);
const labels = [
  ["单实线 ───────", "solid"], ["双下划线 ═══════", "double"], ["粗实线 ━━━━━━━", "thick"], ["点线 ·········", "dotted"],
  ["虚线 - - - - -", "dashed"], ["点划线 ─·─·─·─", "dotDash"], ["双点划线 ─··─··─", "dotDotDash"], ["波浪线 ～～～～", "wavy"],
] as const;

test("逐种切换下划线，保留文字范围、周围字符与撤销历史", async ({ page, request }, info) => {
  const { body, button, commit, remove } = await setup(page, request);
  try {
    for (const [name, value] of labels) {
      const text = await commit(async () => {
        await button("下划线更多选项").click();
        if (value === "dotDotDash") {
          await expect(page.getByRole("menu", { name: "下划线样式" })).toBeInViewport();
          await info.attach("lines.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
        }
        await page.getByRole("menuitem", { name, exact: true }).click();
      });
      expect(text.runs.map(r => [r.start, r.end, r.style.underline])).toEqual([[0,1,false],[1,8,true],[8,9,false]]);
      expect(text.runs[1]!.style.underlineStyle ?? "solid").toBe(value);
      await expect(body.locator("u")).toHaveText("🙂字符测试AB");
      await expectUnderline(body.locator("u"), value);
      check(name, "开始 · 下划线样式");
    }
    check("下划线更多选项");
    const removed = await commit(() => button("下划线").click());
    expect(removed.runs.every(r => !r.style.underline && !r.style.underlineStyle)).toBe(true);
    check("下划线");
    await commit(() => button("撤销").click());
    await page.reload();
    await expect(body.locator("u")).toHaveCSS("text-decoration-style", "wavy");
    await commit(() => button("重做").click());
    await expect(body.locator("u")).toHaveCount(0);
  } finally { await remove(); }
});

test("字符间距与缩放可预览和重置，DOCX 往返、HTML 与重开均保留局部样式", async ({ page, request }, info) => {
  const { body, url, button, commit, read, remove } = await setup(page, request);
  try {
    const metric = async (label: string, value: string, action: string) => {
      await button(label).click();
      const dialog = page.getByRole("dialog", { name: label });
      if (action !== "重置") await dialog.getByRole("slider").fill(value);
      if (action === "应用") {
        const popover = dialog.locator("..");
        await expect(popover).not.toHaveCSS("background-color", "rgba(0, 0, 0, 0)");
        await popover.screenshot({ path: info.outputPath(label + ".png") });
      }
      await dialog.getByRole("button", { name: action, exact: true }).click();
    };
    for (const [label, value, key] of [["字符间距", "1.5", "letterSpacing"], ["字符缩放", "125", "charScale"]] as const) {
      const before = await read();
      await metric(label, value, "取消");
      expect(await read()).toEqual(before);
      await select(body);
      const text = await commit(() => metric(label, value, "应用"));
      expect(text.runs.map(r => [r.start,r.end,r.style[key] ?? null])).toEqual([[0,1,null],[1,8,key === "letterSpacing" ? 2 : Number(value)],[8,9,null]]);
      check(label);
      for (const option of ["取消","应用",label + "滑块"]) check(option,"开始 · " + label);
      await select(body);
    }
    const styled = await commit(async () => {
      await button("下划线更多选项").click();
      await page.getByRole("menuitem", { name: /波浪线/ }).click();
    });
    const expected = { underline: true, underlineStyle: "wavy", letterSpacing: 2, charScale: 125 };
    expect(styled.runs[1]!.style).toMatchObject(expected);
    await page.reload();
    await expect(body.locator('[data-char-scale="125"] u')).toHaveText("🙂字符测试AB");
    await expect(body.locator('[data-run-start="1"]')).toHaveCSS("letter-spacing", "2px");
    await expect(body.locator('[data-run-start="0"]')).toHaveCSS("letter-spacing", "normal");
    await body.screenshot({ path: info.outputPath("styled.png") });
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    const rendered = preview.locator('.document-preview__paper [data-char-scale="125"] u');
    await expect(rendered).toHaveText("🙂字符测试AB");
    await expect(rendered).toHaveCSS("text-decoration-style", "wavy");
    await preview.getByRole("button", { name: "关闭", exact: true }).click();
    const html = await (await request.get(url + "/export/html")).text();
    for (const value of ["letter-spacing:2px", "zoom:125%", "text-decoration-style:wavy"]) expect(html).toContain(value);
    const exported = await request.get(url + "/export/docx");
    expect(exported.ok()).toBeTruthy();
    const buffer = await exported.body();
    await writeFile(info.outputPath("characters.docx"), buffer);
    const imported = await request.post(api + "import", { multipart: { file: { name: "字符格式.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer } } });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const copy = await imported.json() as { id: string };
    try {
      const snapshot = await (await request.get(api + copy.id + "/snapshot")).json() as SnapshotEnvelope;
      if (snapshot.artifact.payload.kind !== "document") throw new Error("未导入文档");
      const content = snapshot.artifact.payload.data.blocks[0]!.content!;
      expect(content.text).toBe(sample);
      expect(content.runs[1]).toMatchObject({ start: 1, end: 8, style: expected });
    } finally { await deleteFixture(request, { artifactId: copy.id, revision: 1 }); }
    for (const [label, key] of [["字符间距", "letterSpacing"], ["字符缩放", "charScale"]] as const) {
      await select(body);
      const cleared = await commit(() => metric(label, "", "重置"));
      expect(cleared.runs[1]!.style[key] ?? null).toBeNull();
      expect(cleared.runs[1]!.style.underlineStyle).toBe("wavy");
      check("重置", "开始 · " + label);
      await commit(() => button("撤销").click());
    }
    await select(body);
    const plain = await commit(() => button("清除格式").click());
    expect(plain.runs.every(r => !r.style.underlineStyle && !r.style.charScale && !r.style.letterSpacing && !r.style.underline)).toBeTruthy();
    check("清除格式");
  } finally { await remove(); }
});

test("开始栏的加粗、斜体、删除线、上标与下标只修改选区，格式刷复制整套样式", async ({ page, request }) => {
  const { body, button, commit, remove } = await setup(page, request);
  try {
    for (const [label, mark, tag] of [["加粗","bold","strong"],["斜体","italic","em"],["删除线","strikethrough","s"]] as const) {
      const content = await commit(() => button(label).click());
      expect(content.runs.map(run => run.style[mark])).toEqual([false,true,false]);
      await expect(body.locator(tag)).toHaveText("🙂字符测试AB");
      check(label);
    }
    for (const [label, align, css] of [["上标 (X²)", "superscript", "super"], ["下标 (X₂)", "subscript", "sub"]] as const) {
      const content = await commit(async () => {
        await button("上标下标").click();
        await page.getByRole("menuitem", { name: label, exact: true }).click();
      });
      expect(content.runs.map(run => run.style.verticalAlign)).toEqual([null,align,null]);
      await expect(body.locator('[data-run-start="1"]')).toHaveCSS("vertical-align", css);
      check(label, "开始 · 上标下标");
    }
    check("上标下标");
    await commit(async () => {
      await button("下划线更多选项").click();
      await page.getByRole("menuitem", { name: /双下划线/ }).click();
    });
    await button("格式刷").click();
    await select(body, 8, 9);
    const painted = await commit(() => button("格式刷").click());
    expect(painted.runs.at(-1)).toMatchObject({ start: 1, end: 9, style: {
      bold: true, italic: true, strikethrough: true, verticalAlign: "subscript", underline: true, underlineStyle: "double",
    } });
    check("格式刷");
    await commit(() => button("撤销").click());
    await expect(body.locator("u")).toHaveText("🙂字符测试AB");
  } finally { await remove(); }
});

test("在光标处设置字符间距，输入前版本不变，输入后保留前后样式", async ({ page, request }) => {
  const { body, button, read, commit, remove } = await setup(page, request);
  try {
    await select(body, 1, 1);
    const before = await read();
    await button("字符间距").click();
    const exact = page.getByRole("spinbutton", { name: "字符间距精确值" });
    await exact.fill("-0.5");
    await exact.press("Enter");
    expect(await read()).toEqual(before);
    await expect(body).toBeFocused();
    const content = await commit(() => page.keyboard.insertText("间距"));
    expect(content.text).toBe("前间距🙂字符测试AB后");
    expect(content.runs.map(run => [run.start,run.end,run.style.letterSpacing ?? null])).toEqual([[0,1,null],[1,3,-0.5],[3,11,null]]);
    await page.reload();
    await expect(body.locator('[data-run-start="1"]')).toHaveCSS("letter-spacing", "-0.5px");
  } finally { await remove(); }
});

test("编辑者写入字符格式，查看者实时收到变更及撤销且不能提交", async ({ request, page, browser }) => {
  const { body, url, button, commit, read, remove } = await setup(page, request);
  const viewer = await fixtureMember("read-" + crypto.randomUUID());
  const headers = actorHeaders(viewer);
  const reader = await browser.newPage(actorSession(headers));
  try {
    const share = await request.put(url + "/collaborators/" + viewer, { data: { role: "viewer" } });
    expect(share.ok()).toBeTruthy();
    await reader.goto("/?doc=" + url.split("/").at(-1) + "&shared=1");
    const article = reader.getByRole("article", { name: "文档正文" });
    await expect(article).toContainText(sample);
    await expect(reader.locator('[contenteditable="true"]')).toHaveCount(0);
    await select(body);
    await commit(async () => {
      await button("下划线更多选项").click();
      await page.getByRole("menuitem", { name: /虚线/ }).click();
    });
    await expect(article.locator("u")).toHaveText("🙂字符测试AB");
    await expect(article.locator("u")).toHaveCSS("text-decoration-style", "dashed");
    await select(body);
    await commit(async () => {
      await button("字符间距").click();
      const dialog = page.getByRole("dialog", { name: "字符间距" });
      await dialog.getByRole("spinbutton").fill("3");
      await dialog.getByRole("button", { name: "应用" }).click();
    });
    const target = article.locator('[data-run-start="1"]');
    await expect(target).toHaveCSS("letter-spacing", "3px");
    const before = await read();
    const snapshot = await (await request.get(url + "/snapshot")).json() as SnapshotEnvelope;
    if (snapshot.artifact.payload.kind !== "document") throw new Error("预期文档");
    const transactionId = crypto.randomUUID();
    const write = await request.post(url + "/transactions", {
      headers: { ...headers, "if-match": '"' + before.revision + '"', "x-transaction-id": transactionId },
      data: { protocolVersion: 1, artifactId: snapshot.artifact.artifactId, baseRevision: before.revision,
        transactionId, intentId: crypto.randomUUID(), actorId: viewer, origin: "local",
        commands: [{ typeId: "document.patchInlineRange", commandId: crypto.randomUUID(),
          payload: { type: "patchInlineRange", blockId: snapshot.artifact.payload.data.root[0],
            range: { start: 1, end: 2 }, patch: { charScale: 80 } } }] },
    });
    expect(write.status()).toBe(403);
    expect(await read()).toEqual(before);
    await commit(() => button("撤销").click());
    await expect(target).toHaveCSS("letter-spacing", "normal");
    await expect(article.locator("u")).toHaveCSS("text-decoration-style", "dashed");
    await reader.reload();
    await expect(article.locator("u")).toHaveCSS("text-decoration-style", "dashed");
  } finally { await reader.close(); await remove(); }
});

const palettes = [
  ["底纹颜色", "底纹颜色更多选项", "shading"],
  ["字体颜色", "字体颜色更多选项", "color"],
  ["文字高亮", "高亮文本更多选项", "highlight"],
] as const;

for (const mode of ["开始", "简约"] as const) {
  test.describe.parallel(mode + " · 独立调色板", () => {
    for (const [title, proTrigger, key] of palettes) {
      test(title + "逐个点击主题和标准色，验证范围、最近使用、自定义、取消和默认值", async ({ page, request }, info) => {
        test.setTimeout(320_000);
        const { body, button, read, remove } = await setup(page, request, mode);
        const trigger = mode === "简约" ? title + "更多选项" : proTrigger;
        const area = mode + " · " + title;
        const panel = page.getByRole("menu", { name: title + "选择" });
        const clearLabel = key==="color"?"默认":"无颜色";
        const open = async () => {
          await button(trigger).click();
          await expect(panel).toBeVisible();
          if(key==="highlight")await panel.getByRole("menuitem",{name:"扩展色板"}).click();
        };
        let revision = (await read()).revision;
        const assertColor = async (hex: string | null) => {
          revision++;
          await expect.poll(async () => (await read()).revision, { intervals: [200, 250, 200] }).toBe(revision);
          await expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
          const { content } = await read();
          expect(content.text).toBe(sample);
          const other = palettes.map(p => p[2]).filter(k => k !== key);
          expect(content.runs.every(r => other.every(field => !r.style[field]))).toBe(true);
          if (hex) {
            expect(content.runs.map(r => [r.start, r.end, r.style[key]?.toLowerCase() ?? null])).toEqual([[0,1,null],[1,8,hex],[8,9,null]]);
            const target = body.locator(key === "shading" ? '[data-shading="true"]' : '[data-run-start="1"]');
            await expect(target).toHaveText("🙂字符测试AB");
            const rgb = "rgb(" + hex.slice(1).match(/../g)!.map(n => parseInt(n,16)).join(", ") + ")";
            await expect(target).toHaveCSS(key === "color" ? "color" : "background-color", rgb);
          } else expect(content.runs.every(r => !r.style[key])).toBe(true);
        };
        try {
          await open();
          const swatches = panel.locator(".toolbar-color-swatch");
          const colors = await swatches.evaluateAll(nodes => nodes.map(el => ({
            label: el.getAttribute("aria-label")!, hex: el.getAttribute("title")!,
          })));
          expect(colors.filter(c => c.label.startsWith("主题色 "))).toHaveLength(60);
          expect(colors.filter(c => c.label.startsWith("标准色 "))).toHaveLength(10);
          expect(new Set(colors.map(c => c.label)).size).toBe(70);
          await page.keyboard.press("Escape");
          await expect(panel).toBeHidden();
          expect((await read()).revision).toBe(revision);
          for (const { label, hex } of colors) {
            await open();
            await panel.getByRole("menuitemradio", { name: label, exact: true }).click();
            await assertColor(hex);
            check(label, area);
          }
          await open();
          const recent = panel.getByRole("group", { name: "最近使用" });
          await expect(recent.getByRole("menuitemradio")).toHaveCount(10);
          await expect(recent.getByRole("menuitemradio").first()).toHaveAttribute("aria-checked", "true");
          await panel.screenshot({ path: info.outputPath(key + ".png") });
          await recent.getByRole("menuitemradio").nth(1).click();
          await assertColor(colors.at(-2)!.hex);
          await open();
          await panel.getByRole("menuitem",{name:"更多颜色"}).click();
          await panel.getByLabel("选择自定义颜色").fill("#345678");
          await expect(panel.getByLabel("Hex",{exact:true})).toHaveValue("345678");
          await panel.getByRole("button",{name:"应用"}).click();
          await assertColor("#345678");
          check("更多颜色",area);
          await open();
          await expect(recent.getByRole("menuitemradio").first()).toHaveAttribute("title", "#345678");
          await panel.getByRole("menuitemradio", { name: clearLabel, exact: true }).click();
          await assertColor(null);
          await open();
          await expect(panel.getByRole("menuitemradio", { name: clearLabel, exact: true })).toHaveAttribute("aria-checked", "true");
          await page.keyboard.press("Escape");
          await expect(panel).toBeHidden();
          check(clearLabel, area);
          await button(title).click();
          await assertColor("#345678");
          check(title, mode);
          check(trigger, mode);
          await page.reload();
          await expect(body).toHaveText(sample);
          expect((await read()).content.runs[1].style[key]?.toLowerCase()).toBe("#345678");
        } finally { await remove(); }
      });
    }

  });
  test.describe.parallel(mode + " · 字体目录", () => {
    for (let offset = 0; offset < 114; offset += 30) {
      test("逐项加载与保存字体，第 " + (1 + offset / 30) + " 组", async ({ page, request }) => {
        test.setTimeout(180_000);
        const { body, toolbar, commit, read, remove } = await setup(page, request, mode);
        const errors: string[] = [];
        page.on("pageerror", error => errors.push(error.stack ?? error.message));
        const combo = toolbar.getByRole("combobox", { name: "字体", exact: true });
        const list = page.getByRole("listbox", { name: "字体", exact: true });
        try {
          await combo.click();
          const options = await list.getByRole("option").evaluateAll(items => items.slice(1).map(node => ({
            label: node.getAttribute("aria-label")!, family: (node as HTMLElement).style.fontFamily,
          })));
          expect(options).toHaveLength(114);
          expect(new Set(options.map(o => o.family)).size).toBe(114);
          await page.keyboard.press("Escape");
          const group = options.slice(offset, offset + 30);
          await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
          expect(await page.locator("link[data-office-font]").count()).toBeLessThan(options.length);
          for (const { label, family } of group) {
            const content = await commit(async () => {
              await combo.click();
              const search = page.getByRole("textbox", { name: "搜索字体" });
              await search.fill(label);
              await list.getByRole("option", { name: label, exact: true }).click();
              await expect(list, label).toBeHidden({ timeout: 30_000 });
              await expect.poll(() => errors.length ? errors.join("\n") : combo.textContent(), { message: label }).toContain(label);
              expect(errors).toEqual([]);
            });
            expect(content.text).toBe(sample);
            expect(content.runs.map(r => [r.start,r.end,r.style.fontFamily])).toEqual([[0,1,null],[1,8,family],[8,9,null]]);
            await expect(combo).toContainText(label);
            await expect(body.locator('[data-run-start="1"]')).toHaveCSS("font-family", family);
            check(label, mode + " · 字体");
          }
          await page.reload();
          await expect(body).toHaveText(sample);
          expect((await read()).content.runs[1].style.fontFamily).toBe(group.at(-1)!.family);
          await select(body);
          const cleared = await commit(async () => {
            await combo.click();
            await list.getByRole("option", { name: "默认字体" }).click();
          });
          expect(cleared.runs.every(r => !r.style.fontFamily)).toBe(true);
          check("字体", mode);
          check("默认字体", mode + " · 字体");
          check("搜索字体", mode + " · 字体");
        } finally { await remove(); }
      });
    }
  });

  test(mode + " · 逐项应用字号和默认字号，保持 Unicode 选区", async ({page, request}) => {
    test.setTimeout(110_000);
    const { body, toolbar, commit, remove } = await setup(page, request, mode);
    const combo = toolbar.getByRole("combobox", { name: "字号", exact: true });
    const list = page.getByRole("listbox", { name: "字号", exact: true });
    try {
      await combo.click();
      const names = await list.getByRole("option").allTextContents();
      expect(names).toEqual(sizeNames);
      for (const label of names) {
        const text = await commit(async () => {
          if (!await list.isVisible()) await combo.click();
          await list.getByRole("option", { name: label, exact: true }).click();
        });
        expect(text.text).toBe(sample);
        if (label === "默认字号") expect(text.runs.every(r => !r.style.fontSize)).toBe(true);
        else {
          const size = sizeValue(label);
          expect(text.runs.map(r => [r.start,r.end,r.style.fontSize])).toEqual([[0,1,null],[1,8,size],[8,9,null]]);
          const run = body.locator('[data-run-start="1"]');
          await expect.poll(() => run.evaluate(el => parseFloat(getComputedStyle(el).fontSize))).toBeCloseTo(size * 4 / 3, 2);
          await expect(combo).toContainText(canonical(size));
        }
        check(label, mode + " · 字号");
      }
      check("字号", mode);
    } finally { await remove(); }
  });}

test("字体设置拒绝越界值，混合字号逐段增减并整批撤销和重做", async ({ page, request }, info) => {
  const { body, button, commit, read, remove } = await setup(page, request);
  const dialog = page.getByRole("dialog", { name: "字体设置" });
  const size = dialog.getByRole("spinbutton", { name: "字号" });
  const confirm = dialog.getByRole("button", { name: "确定" });
  const change = async (value: string) => {
    await button("字体设置").click();
    await size.fill(value);
    return commit(() => confirm.click());
  };
  try {
    const before = await read();
    await button("字体设置").click();
    for (const value of ["513", "0", "-1"]) {
      await size.fill(value);
      await expect(confirm).toBeDisabled();
      await expect(dialog.getByRole("alert")).toBeVisible();
    }
    await size.fill("10.5");
    await dialog.getByRole("button", { name: "取消" }).click();
    expect(await read()).toEqual(before);
    await select(body,1,4);
    const start = await change("10.5");
    expect(start.runs[1]).toMatchObject({start:1,end:4,style:{fontSize:10.5}});
    await select(body,4,8);
    const mixed = await change("120");
    expect(mixed.runs[2]).toMatchObject({start:4,end:8,style:{fontSize:120}});
    await expect(page.getByRole("tabpanel", { name: "开始", exact: true }).getByRole("combobox", { name:"字号" })).toContainText("120");
    check("字体设置");
    await select(body);
    const larger = await commit(() => button("增大字号").click());
    expect(larger.runs.map(r=>[r.start,r.end,r.style.fontSize])).toEqual([[0,1,null],[1,4,11.5],[4,8,121],[8,9,null]]);
    await body.screenshot({path:info.outputPath("sizes.png")});
    check("增大字号");
    expect(await commit(() => button("撤销").click())).toEqual(mixed);
    await page.reload();
    await expect(body).toHaveText(sample);
    expect(await commit(() => button("重做").click())).toEqual(larger);
    check("重做");
    await select(body);
    expect(await commit(() => button("减小字号").click())).toEqual(mixed);
    check("减小字号");
  } finally { await remove(); }
});

test("底纹、文字高亮和字体颜色独立清除，预览和 DOCX 往返保留两层背景", async ({ page, request }, info) => {
  const { body, button, url, commit, remove } = await setup(page, request);
  const fields = (s: {color?: string|null; shading?: string|null; highlight?: string|null}) =>
    [s.color?.toLowerCase(),s.shading?.toLowerCase(),s.highlight?.toLowerCase()];
  const expected = ["#ff0000","#ffff00","#ffff00"];
  try {
    await commit(() => button("底纹颜色").click());
    await commit(() => button("文字高亮").click());
    const styled = await commit(() => button("字体颜色").click());
    expect(fields(styled.runs[1].style)).toEqual(expected);
    await page.reload();
    const outer = body.locator('[data-shading="true"]');
    await expect(outer).toHaveCSS("background-color","rgb(255, 255, 0)");
    await expect(outer.locator('[data-run-start="1"]')).toHaveCSS("background-color","rgb(255, 255, 0)");
    await body.screenshot({ path: info.outputPath("layered.png") });
    await page.getByRole("button", { name: "分页预览", exact: true }).click();
    const preview = page.getByRole("dialog", { name: "分页预览" });
    await expect(preview.locator('.document-preview__paper [data-shading="true"]')).toHaveText("🙂字符测试AB");
    await preview.getByRole("button", { name: "关闭", exact: true }).click();
    const html = (await (await request.get(url + "/export/html")).text()).toLowerCase();
    for (const token of ['data-shading="true"',...expected]) expect(html).toContain(token);
    const exported = await request.get(url + "/export/docx");
    expect(exported.ok()).toBe(true);
    const buffer = await exported.body();
    await writeFile(info.outputPath("colors.docx"), buffer);
    const imported = await request.post(api + "import", { multipart: { file: { name: "文字颜色.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer } } });
    expect(imported.ok(), await imported.text()).toBeTruthy();
    const copy = await imported.json() as { id:string };
    try {
      const {artifact} = await (await request.get(api + copy.id + "/snapshot")).json() as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw new Error("文档导入失败");
      const content = artifact.payload.data.blocks[0].content!;
      expect(content.text).toBe(sample);
      expect(content.runs[1]).toMatchObject({start:1,end:8});
      expect(fields(content.runs[1].style)).toEqual(expected);
    } finally { await deleteFixture(request, { artifactId:copy.id, revision:1 }); }
    await select(body);
    const plain = await commit(() => button("文字高亮").click());
    expect(fields(plain.runs[1].style)).toEqual([expected[0],expected[1],undefined]);
    await expect(outer).toHaveCSS("background-color","rgb(255, 255, 0)");
    await expect(outer.locator('[data-run-start="1"]')).toHaveCSS("background-color","rgba(0, 0, 0, 0)");
    await commit(() => button("文字高亮").click());
    const noShade = await commit(() => button("底纹颜色").click());
    expect(fields(noShade.runs[1].style)).toEqual([expected[0],undefined,expected[2]]);
    await expect(outer).toHaveCount(0);
    await commit(() => button("底纹颜色").click());
    const cleared = await commit(() => button("清除格式").click());
    expect(cleared.runs.every(r => fields(r.style).every(c => !c))).toBe(true);
  } finally { await remove(); }
});

for (const [name, key, min, max, step] of [
  ["字符间距", "letterSpacing", -50, 50, 0.1],
  ["字符缩放", "charScale", 1, 200, 1],
] as const) {
  test(name + "连续微调、拖动边界和精确输入保留同一选区", async ({ page, request }, info) => {
    const { body, url, button, commit, read, remove } = await setup(page, request);
    const spacing = key === "letterSpacing";
    const dialog = page.getByRole("dialog", { name });
    const slider = dialog.getByRole("slider");
    const exact = dialog.getByRole("spinbutton");
    const plus = dialog.getByRole("button", { name: "增加" + name });
    const minus = dialog.getByRole("button", { name: "减少" + name });
    async function verify(action: () => Promise<void>, expected: number) {
      const content = await commit(action);
      expect(content.text).toEqual(sample);
      expect(content.runs.map(r => [r.start, r.end])).toEqual([[0,1],[1,8],[8,9]]);
      expect(content.runs[1]!.style[key]).toBeCloseTo(spacing ? expected * 4 / 3 : expected, 4);
      for (const i of [0, 2]) expect(content.runs[i]!.style[key] ?? null).toBeNull();
    }
    try {
      if (spacing) await commit(async () => {
        await button("下划线更多选项").click();
        await page.getByRole("menuitem", { name: /^双点划线/ }).click();
      });
      await button(name).click();
      await expect(slider).toHaveAttribute("step", String(step));
      await expect(slider).toHaveAttribute("min", String(min));
      await expect(slider).toHaveAttribute("max", String(max));
      await expect(dialog).toContainText(spacing ? "标准" : "100%");
      const base = spacing ? 0 : 100;
      await verify(() => plus.click(), base + step);
      await verify(() => plus.click(), base + 2 * step);
      await verify(() => minus.click(), base + step);
      await expect(dialog).toContainText(spacing ? "加宽 0.1 磅" : "101%");
      await info.attach(spacing ? "spacing.png" : "scale.png", { body: await page.screenshot({ animations: "disabled" }), contentType: "image/png" });
      if (spacing) {
        await expectUnderline(body.locator("u"), "dotDotDash");
        const exported = await request.get(url + "/export/docx");
        expect(exported.ok()).toBeTruthy();
        await info.attach("characters.docx", { body: await exported.body(), contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
      }
      for (const end of [min, max]) {
        const box = (await slider.boundingBox())!;
        await verify(async () => {
          await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
          await page.mouse.down();
          await page.mouse.move(box.x + (end === min ? -10 : box.width + 10), box.y + box.height / 2, { steps: 6 });
          await page.mouse.up();
        }, end);
        await expect(end === min ? minus : plus).toBeDisabled();
        await expect(dialog).toContainText(end + (spacing ? " 磅" : "%"));
      }
      const saved = await read();
      await exact.fill(spacing ? "-129" : "2.5");
      await expect(dialog.getByRole("button", { name: "应用" })).toBeDisabled();
      await exact.press("Enter");
      expect(await read()).toEqual(saved);
      await exact.fill(spacing ? "2" : "240");
      await verify(() => exact.press("Enter"), spacing ? 1.5 : 240);
      await expect(dialog).toBeHidden();
      await page.reload();
      await expect(body).toHaveText(sample);
      if (spacing) await expectUnderline(body.locator("u"), "dotDotDash");
      else await expect(body.locator('[data-char-scale="240"]')).toHaveText("🙂字符测试AB");
      for (const label of ["减少" + name, "增加" + name, name + "精确值"]) check(label, "开始 · " + name);
    } finally { await remove(); }
  });
}

test("字体设置逐项预览中西文字号，选择、取消与窄屏提交使用同一磅值", async ({ page, request }, info) => {
  const { body, button, commit, read, remove } = await setup(page, request);
  const dialog = page.getByRole("dialog", { name: "字体设置" });
  const preset = dialog.getByLabel("预设字号");
  const input = dialog.getByRole("spinbutton", { name: "字号", exact: true });
  const preview = dialog.locator(".font-settings__preview span");
  const inspect = (label: string) => check(label, "开始 · 字体设置");
  try {
    const before = await read();
    await button("字体设置").click();
    expect(await preset.locator("option").allTextContents()).toEqual(sizeNames);
    for (const name of sizeNames) {
      await preset.selectOption({label: name});
      const points = name === "默认字号" ? 11 : sizeValue(name);
      await expect(input).toHaveValue(name === "默认字号" ? "" : String(points));
      await expect(preset).toHaveValue(name === "默认字号" ? "" : canonical(points));
      await expect.poll(() => preview.evaluate(el => parseFloat(getComputedStyle(el).fontSize))).toBeCloseTo(points * 4 / 3, 2);
      check(name, "字体设置 · 预设字号");
    }
    inspect("预设字号");
    await input.fill("10.5");
    await expect(preset).toHaveValue("五号");
    inspect("字号");
    for (const [name, property, style] of [["加粗","font-weight","700"],["斜体","font-style","italic"],["下划线","text-decoration-line","underline"],["删除线","text-decoration-line","line-through"]] as const) {
      const toggle = dialog.getByLabel(name, { exact:true });
      await toggle.check();
      await expect(preview).toHaveCSS(property, style);
      await toggle.uncheck();
      inspect(name);
    }
    await dialog.getByRole("combobox", { name:"中文字体", exact:true }).click();
    await page.getByRole("option", {name:"默认字体",exact:true}).click();
    await expect(page.locator(".oo-font-picker")).toBeHidden();
    inspect("中文字体");
    await info.attach("font-settings.png", {body:await dialog.screenshot(),contentType:"image/png"});
    await dialog.getByRole("button", { name:"取消" }).click();
    expect(await read()).toEqual(before);
    inspect("取消");
    await button("字体设置").click();
    await input.fill("12.75");
    await expect(preview).toHaveCSS("font-size", "17px");
    await dialog.getByRole("button",{name:"关闭字体设置"}).click();
    expect(await read()).toEqual(before);
    inspect("关闭字体设置");
    await button("字体设置").click();
    await page.setViewportSize({width:390,height:780});
    await preset.selectOption({label:"小一"});
    await expect(input).toHaveValue("24");
    await expect(preview).toHaveCSS("font-size","32px");
    expect(await dialog.evaluate(el => el.scrollWidth-el.clientWidth)).toBe(0);
    await info.attach("font-narrow.png", {body:await page.screenshot(),contentType:"image/png"});
    const content = await commit(() => dialog.getByRole("button",{name:"确定"}).click());
    expect(content.runs.map(r => [r.start,r.end,r.style.fontSize])).toEqual([[0,1,null],[1,8,24],[8,9,null]]);
    inspect("确定");
    await page.reload();
    await expect(body.locator('[data-run-start="1"]')).toHaveCSS("font-size","32px");
  } finally { await remove(); }
});
