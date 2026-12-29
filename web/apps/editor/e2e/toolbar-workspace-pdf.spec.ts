import { randomUUID } from "node:crypto";
import jsQR from "jsqr";
import { test, expect, type Page } from "@playwright/test";
import { pdfRoot, pdfButton as btn, uploadPdf, selectPdfText, pdfFixture } from "./support/pdfFixture.js";
import { checkedControl } from "./support/toolbarChecks.js";
import { readFile } from "node:fs/promises";
import { unzipSync } from "fflate";
const mark = (area: string, ...labels: string[]) => labels.forEach((l) => checkedControl("PDF", area, l));
test("PDF 上传、逐字标注、定位、讨论和删除均保留原件与版本", async ({ page, request }, info) => {
  test.setTimeout(60000);
  const issues: string[] = [];
  page.on("pageerror", (e) => issues.push(e.message));
  const id = await uploadPdf(page);
  try {
    const url = pdfRoot + "/" + id;
    const snapshot = async () => (await (await request.get(url + "/snapshot")).json()).artifact;
    const before = await snapshot();
    expect(before.payload.data.elements[0]).toMatchObject({ typeId: "whiteboard.pdf", attrs: { pages: 3 } });
    await expect(page.locator(".pdf-paper[data-ready=true]")).toBeVisible();
    await selectPdfText(page, "Procurement");
    await btn(page, "高亮").click();
    await expect(page.locator(".pdf-mark.highlight")).toHaveCount(1);
    const paper = page.locator(".pdf-paper[data-ready=true]");
    const pick = (name: string) => btn(page, name).click();
    const read = async () => (await (await request.get(url + "/reviews")).json()).threads;
    await expect
      .poll(async () => (await read())[0].anchor.pdf)
      .toMatchObject({ page: 1, quote: "Procurement", style: "highlight", color: "yellow" });
    await pick("批注列表");
    await expect(page.getByRole("complementary", { name: "PDF 批注" })).toBeHidden();
    await pick("批注列表");
    await expect(page.getByRole("complementary", { name: "PDF 批注" })).toBeVisible();
    await pick("下一页");
    await expect(paper).toHaveAttribute("data-page", "2");
    await selectPdfText(page, "Delivery");
    await pick("蓝色");
    await pick("下划线");
    await expect(page.locator(".pdf-mark.underline")).toHaveCount(1);
    await page.getByLabel("页码", { exact: true }).fill("3");
    await page.getByLabel("页码", { exact: true }).press("Enter");
    await expect(paper).toHaveAttribute("data-page", "3");
    await selectPdfText(page, "Settlement");
    await pick("红色");
    await pick("删除线");
    await expect(page.locator(".pdf-mark.strikeout")).toHaveCount(1);
    await pick("上一页");
    await expect(paper).toHaveAttribute("data-page", "2");
    await page.getByLabel("缩放比例").selectOption("1.25");
    await expect.poll(async () => Math.round((await paper.boundingBox())?.width ?? 0)).toBe(750);
    await pick("绿色");
    await pick("添加批注");
    await page.locator(".pdf-pick").click({ position: { x: 210, y: 240 } });
    await page.getByLabel("批注内容").fill("复核数量");
    await pick("取消批注");
    expect(await read()).toHaveLength(3);
    await selectPdfText(page, "Delivery");
    await pick("添加批注");
    await page.getByLabel("批注内容").fill("核对交付时间");
    await pick("发布批注");
    await expect(page.locator("article").getByText("核对交付时间")).toBeVisible();
    await page.getByLabel("回复内容").fill("已于周一交付");
    await pick("回复");
    await expect(page.locator("article").getByText("已于周一交付")).toBeVisible();
    await pick("解决批注");
    await expect(btn(page, "重新打开")).toBeVisible();
    await pick("重新打开");
    await expect(btn(page, "解决批注")).toBeVisible();
    await pick("黄色");
    await pick("添加批注");
    await page.locator(".pdf-pick").click({ position: { x: 235, y: 275 } });
    await page.getByLabel("批注内容").fill("页面备注");
    let release!: () => void;
    const hold = new Promise<void>(resolve => { release = resolve; });
    await page.route("**/api/artifacts/" + id + "/reviews", async route => {
      if (route.request().method() === "POST") await hold;
      await route.continue();
    });
    try {
      await pick("发布批注");
      await expect(page.getByText("正在保存批注…")).toBeVisible();
      await expect(btn(page,"返回文件列表")).toBeDisabled();
      await expect(page.getByLabel("批注内容")).toBeDisabled();
    } finally { release(); }
    await expect(page.getByRole("button", { name: "查看原文 页面备注" })).toBeVisible();
    await expect(btn(page,"返回文件列表")).toBeEnabled();
    await expect.poll(async () => (await read()).length).toBe(5);
    await page.reload();
    await expect(paper).toHaveAttribute("data-page", "1");
    await page.getByRole("button", { name: "查看原文 页面备注" }).click();
    await expect(paper).toHaveAttribute("data-page", "2");
    await expect(page.locator(".pdf-mark.note")).toHaveCount(2);
    await expect(page.getByText("已于周一交付")).toBeVisible();
    const stored = await read();
    expect(
      stored
        .map((item: import("@open-office/schema/api").WhiteboardReviewThread) => item.anchor.pdf!)
        .map((p: import("@open-office/schema/api").PdfSelection) => [p.style, p.color, p.page]),
    ).toEqual([
      ["highlight", "yellow", 1],
      ["underline", "blue", 2],
      ["strikeout", "red", 3],
      ["note", "green", 2],
      ["note", "yellow", 2],
    ]);
    await page.screenshot({ path: info.outputPath("pdf.png") });
    await pick("删除批注");
    await pick("取消删除");
    expect(await read()).toHaveLength(5);
    await pick("删除批注");
    await pick("确认删除批注");
    await expect(page.getByText("页面备注")).toHaveCount(0);
    expect(await read()).toHaveLength(4);
    await pick("分享");
    await expect(page.getByLabel("PDF链接")).toHaveValue(new RegExp(id));
    await pick("关闭");
    const [original] = await Promise.all([
      page.waitForEvent("download"),
      page.getByText("下载原件", { exact: true }).click(),
    ]);
    expect(await readFile(await original.path())).toEqual(pdfFixture());
    expect(await (await request.get(url + "/export/originalOrSvg")).body()).toEqual(pdfFixture());
    const copy = await request.post(url + "/revisions/1/copy", { headers: { "x-transaction-id": randomUUID() } });
    expect(copy.ok(), await copy.text()).toBeTruthy();
    const child = pdfRoot + "/" + (await copy.json()).id;
    try {
      expect(await (await request.get(child + "/source")).body()).toEqual(pdfFixture());
      expect((await (await request.get(child + "/reviews")).json()).threads).toEqual([]);
    } finally {
      await request.delete(child);
    }
    await pick("返回文件列表");
    await expect(page.locator(".head-actions")).toBeVisible();
    expect(issues).toEqual([]);
    mark("阅读与文件", "返回文件列表", "下载原件", "分享", "批注列表");
    mark(
      "工具栏",
      "上一页",
      "下一页",
      "页码",
      "缩放比例",
      "高亮",
      "下划线",
      "删除线",
      "添加批注",
      "黄色",
      "红色",
      "绿色",
      "蓝色",
    );
    mark(
      "批注",
      "批注内容",
      "取消批注",
      "发布批注",
      "回复内容",
      "回复",
      "解决批注",
      "重新打开",
      "删除批注",
      "取消删除",
      "确认删除批注",
      "查看原文",
    );
    expect(await snapshot()).toEqual(before);
  } finally {
    await request.delete(pdfRoot + "/" + id);
  }
});

async function pixels(page: Page, bytes: Uint8Array) {
  return page.evaluate(async (data) => {
    const img = await createImageBitmap(await (await fetch("data:image/png;base64," + data)).blob());
    const w = img.width,
      h = img.height;
    const c = document.createElement("canvas");
    c.width = w;
    c.height = h;
    const ctx = c.getContext("2d")!;
    ctx.drawImage(img, 0, 0);
    const corner = ctx.getImageData(5, h - 5, 1, 1).data;
    const qr = Array.from(ctx.getImageData(w - 220, h - 220, 220, 220).data);
    const watermark = ctx.getImageData(
      Math.floor(w / 4),
      Math.floor(h * 0.47),
      Math.floor(w / 2),
      Math.floor(h * 0.06),
    ).data;
    const band = ctx.getImageData(
      Math.floor(w * 0.14),
      Math.floor(h * 0.155),
      Math.floor(w * 0.45),
      Math.floor(h * 0.1),
    ).data;
    return {
      w,
      h,
      qr,
      paper: ctx.getImageData(w - 5, 5, 1, 1).data[0]!,
      corner: Array.from(corner),
      ink: watermark.some((v) => v < 250),
      yellow: band.some((v, i) => i % 4 === 0 && v > 230 && band[i + 2]! < 195),
    };
  }, Buffer.from(bytes).toString("base64"));
}

test("PDF 转图片逐页核对清晰度、范围、颜色、二维码、水印和标记", async ({ page, request }, info) => {
  test.setTimeout(90000);
  const id = await uploadPdf(page);
  const click = (n: string) => btn(page, n).click();
  const dialog = page.getByRole("dialog", { name: "PDF 转图片" });
  const option = (name: string, value: string) => dialog.getByLabel(name, { exact: true }).selectOption(value);
  async function download() {
    const [file] = await Promise.all([page.waitForEvent("download"), click("导出图片")]);
    return readFile(await file.path());
  }
  try {
    await selectPdfText(page, "Procurement");
    await click("高亮");
    await expect(page.locator(".pdf-mark")).toHaveCount(1);
    await click("PDF 转图片");
    await option("转换范围", "custom");
    await dialog.getByLabel("指定页码", { exact: true }).fill("4");
    await click("导出图片");
    await expect(dialog.getByRole("status")).toContainText("页码超出范围");
    await click("取消");
    await expect(dialog).toBeHidden();
    await click("PDF 转图片");
    await option("清晰度", "1");
    const standard = await pixels(page, await download());
    expect([standard.w, standard.h, standard.ink, standard.yellow]).toEqual([420, 560, false, true]);
    expect(standard.paper).toBeGreaterThan(240);
    expect(standard.corner[2]).toBeGreaterThan(standard.corner[0]!);
    await click("PDF 转图片");
    await option("转换范围", "custom");
    await dialog.getByLabel("指定页码", { exact: true }).fill("1,3");
    await option("清晰度", "3");
    await option("图片主题", "gray");
    await dialog.getByLabel("包含标记").uncheck();
    await dialog.getByLabel("文字水印").fill("INTERNAL");
    await dialog.getByLabel("添加文件二维码").check();
    await page.screenshot({ path: info.outputPath("pdf-export.png") });
    const zip = unzipSync(await download());
    expect(Object.keys(zip)).toEqual(["page-0001.png", "page-0003.png"]);
    const converted = await pixels(page, zip["page-0001.png"]!);
    expect([converted.w, converted.h, converted.ink, converted.yellow]).toEqual([1260, 1680, true, false]);
    expect(converted.corner[0]).toBe(converted.corner[2]);
    const url = jsQR(Uint8ClampedArray.from(converted.qr), 220, 220)?.data;
    expect(url).toBe(new URL("/?doc=" + id + "&shared=1", page.url()).href);
    await click("PDF 转图片");
    await option("转换范围", "all");
    await option("图片格式", "jpeg");
    await option("图片主题", "night");
    const all = unzipSync(await download());
    expect(Object.keys(all)).toEqual(["page-0001.jpg", "page-0002.jpg", "page-0003.jpg"]);
    const second = all["page-0002.jpg"]!;
    expect(Array.from(second.slice(0, 2))).toEqual([255, 216]);
    const night = await pixels(page, second);
    expect([night.w, night.h]).toEqual([1200, 1000]);
    expect(night.paper).toBeLessThan(40);
    expect(night.corner[2]).toBeGreaterThan(night.corner[0]!);
    mark("阅读与文件", "PDF 转图片");
    mark(
      "转图片",
      "转换范围",
      "清晰度",
      "指定页码",
      "图片格式",
      "图片主题",
      "文字水印",
      "包含标记",
      "添加文件二维码",
      "取消",
      "导出图片",
    );
  } finally {
    await request.delete(pdfRoot + "/" + id);
  }
});

test("PDF 伪装文件、非法选区、协作者和原件权限边界", async ({ request, page, browser }) => {
  const bad = await request.post(pdfRoot + "/import", {
    multipart: { file: { name: "bad.pdf", mimeType: "application/pdf", buffer: Buffer.from("%PDF-1.7\nbroken") } },
  });
  expect(bad.status()).toBe(400);
  const id = await uploadPdf(page);
  const url = pdfRoot + "/" + id;
  const body = (n: number) => ({
    threadId: randomUUID(),
    messageId: randomUUID(),
    body: "请检查",
    anchor: {
      version: 1,
      revision: 1,
      x: 0.1,
      y: 0.2,
      pdf: { style: "note", color: "blue", page: n, rects: [[0.1, 0.2, 0.4, 0.1]], quote: "test" },
    },
  });
  try {
    expect((await request.post(url + "/reviews", { data: body(4) })).status()).toBe(400);
    const out = body(1);
    out.anchor.pdf.rects[0]![2] = 1;
    expect((await request.post(url + "/reviews", { data: out })).status()).toBe(400);
    const item = body(1);
    const write = () => request.post(url + "/reviews", { data: item });
    expect((await write()).ok()).toBe(true);
    expect((await (await write()).json()).threads).toHaveLength(1);
    const thread = url + "/reviews/" + item.threadId;
    const del = { expectedStateVersion: 0, expectedMessages: 1 };
    expect(
      (await request.post(thread + "/messages", { data: { messageId: randomUUID(), body: "回复" } })).ok(),
    ).toBe(true);
    expect((await request.delete(thread, { data: del })).status()).toBe(409);
    const transactionId = randomUUID();
    expect(
      (
        await request.post(url + "/transactions", {
          headers: { "x-transaction-id": transactionId, "If-Match": '"1"' },
          data: {
            protocolVersion: 1,
            transactionId,
            intentId: randomUUID(),
            artifactId: id,
            actorId: "dev-user",
            baseRevision: 1,
            origin: "local",
            commands: [
              {
                commandId: "delete",
                typeId: "whiteboard.deleteElement",
                payload: { type: "deleteElement", elementId: "pdf-source" },
              },
            ],
          },
        })
      ).status(),
    ).toBe(400);
    if (process.env.OO_TRUST_USER_HEADER === "1") {
      const headers = { "x-oo-user": "pdf-reader" };
      expect((await request.put(url + "/collaborators/pdf-reader", { data: { role: "viewer" } })).ok()).toBe(true);
      const peer = await browser.newPage({ extraHTTPHeaders: headers });
      try {
        await peer.goto("/?doc=" + id + "&shared=1");
        await expect(peer.locator(".pdf-paper[data-ready=true]")).toBeVisible();
        await expect(btn(peer, "添加批注")).toBeDisabled();
        expect((await request.post(url + "/reviews", { data: body(1), headers })).status()).toBe(403);
        const security = await (await request.get(url + "/security")).json();
        expect(
          (
            await request.put(url + "/security", { data: { ...security, allowComments: true, allowCopy: false } })
          ).ok(),
        ).toBe(true);
        expect((await request.delete(thread, { data: { ...del, expectedMessages: 2 }, headers })).status()).toBe(
          403,
        );
        for (const path of ["/source", "/export/pdf", "/export/originalOrSvg"])
          expect((await request.get(url + path, { headers })).status()).toBe(403);
      } finally {
        await peer.close();
      }
    }
  } finally {
    await request.delete(url);
  }
});

test("PDF 跨页反向选字逐页保存，框选扫描区域并刷新", async ({page, request}) => {
  const id = await uploadPdf(page);
  const url = pdfRoot + "/" + id;
  try {
    await btn(page, "跨页选取").click();
    const sheets = page.locator(".pdf-paper[data-ready=true]");
    await expect(sheets).toHaveCount(2);
    const layers = page.locator(".pdf-text");
    await layers.evaluateAll(nodes => {
      const start = Array.from(nodes[0].querySelectorAll("span")).find(n => n.textContent === "AgentBuff Office")!.firstChild!;
      const end = Array.from(nodes[1].querySelectorAll("span")).find(n => n.textContent === "Delivery")!.firstChild!;
      window.getSelection()!.setBaseAndExtent(end,8,start,0);
      nodes[0].dispatchEvent(new PointerEvent("pointerup",{bubbles:true}));
    });
    await expect(page.locator(".pdf-status")).toContainText("已跨页选取");
    mark("工具栏","跨页选取");
    await btn(page, "下划线").click();
    await expect(sheets.first().locator(".pdf-mark.underline")).toHaveCount(1);
    await expect(sheets.last().locator(".pdf-mark.underline")).toHaveCount(1);
    const marks = async () => (await (await request.get(url + "/reviews")).json()).threads
      .map((t: {anchor:{pdf:{page:number;quote:string}}}) => t.anchor.pdf).sort((a:{page:number}, b:{page:number}) => a.page - b.page);
    expect(await marks()).toMatchObject([{page:1,quote:"AgentBuff Office"},{page:2,quote:"Delivery"}]);
    await btn(page,"框选区域").click();
    const region = sheets.first().locator(".pdf-region");
    await region.scrollIntoViewIfNeeded();
    const r = (await region.boundingBox())!;
    await page.mouse.move(r.x+r.width*0.65, r.y+r.height*0.48);
    await page.mouse.down();
    await page.mouse.move(r.x+r.width*0.35,r.y+r.height*0.38);
    await page.mouse.up();
    await btn(page,"高亮").click();
    await expect(sheets.first().locator(".pdf-mark.highlight")).toHaveCount(1);
    await page.reload();
    await expect(page.locator(".pdf-mark.highlight")).toHaveCount(1);
    expect((await marks()).find((m:{quote:string}) => m.quote === "〔框选区域〕")).toMatchObject({page:1,style:"highlight"});
    mark("工具栏","框选区域");
  } finally { await request.delete(url); }
});

test("禁下载只请求单页图片，强制水印写入像素，撤权后在旧窗口拒绝翻页", async ({ browser, page, request }) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需本机多身份测试服务");
  const id = await uploadPdf(page);
  const url = pdfRoot + "/" + id;
  const headers = { "x-oo-user": "restricted-pdf" };
  const peer = await browser.newPage({extraHTTPHeaders: headers});
  const paths: string[] = [];
  peer.on("request", r => paths.push(new URL(r.url()).pathname));
  try {
    const acl = url + "/collaborators/restricted-pdf";
    const set = async (allowCopy: boolean, watermark: boolean) => {
      const policy = await (await request.get(url + "/security")).json();
      expect((await request.put(url + "/security", { data: {
        ...policy, allowCopy, watermark, caption: "内部", allowComments: true,
      }})).ok()).toBe(true);
    };
    const path = url + "/projection/pdf/";
    expect((await request.get(path + "1", {headers})).status()).toBe(403);
    expect((await request.put(acl, {data:{role:"viewer"}})).ok()).toBeTruthy();
    await set(false, false);
    for (const n of [0,4]) expect((await request.get(path + n, {headers})).status()).toBe(400);
    // Authorized previews can queue for 10s, then render for 15s before PNG encoding.
    // Keep the shorter default for invalid pages and denied access.
    const preview = () => request.get(path + "1", { headers, timeout: 30_000 });
    const raw = await preview();
    expect(raw.status()).toBe(200);
    expect(raw.headers()["content-type"]).toBe("image/png");
    expect(raw.headers()["cache-control"]).toContain("no-store");
    const plain = await raw.body();
    expect(plain.subarray(1,4).toString()).toBe("PNG");
    expect(plain.includes(Buffer.from("%PDF-"))).toBe(false);
    await peer.goto("/?doc=" + id + "&shared=1");
    const ready = peer.locator(".pdf-paper[data-ready=true] canvas");
    await expect(ready).toBeVisible();
    await expect(peer.locator(".pdf-text")).toHaveCount(0);
    await expect(peer.getByText("下载原件")).toHaveCount(0);
    await expect(btn(peer, "PDF 转 Office")).toHaveCount(0);
    await expect(btn(peer,"添加批注")).toBeEnabled();
    await btn(peer,"下一页").click();
    await expect(peer.locator('.pdf-paper[data-page="2"][data-ready=true]')).toBeVisible();
    expect(paths.filter(p => p.endsWith("/source") || p.includes("/export/"))).toEqual([]);
    await set(true,true);
    const marked = await preview();
    expect(marked.status()).toBe(200);
    expect((await marked.body()).equals(plain)).toBe(false);
    for (const p of ["/source", "/export/pdf","/export/originalOrSvg"])
      expect((await request.get(url + p,{headers})).status()).toBe(403);
    expect((await request.get(url+"/source")).status()).toBe(200);
    await peer.reload();
    await expect(ready).toBeVisible();
    expect(paths.some(p=>p.endsWith("/source"))).toBe(false);
    expect((await request.delete(acl)).ok()).toBe(true);
    expect((await request.get(path + "2",{headers})).status()).toBe(403);
    await btn(peer,"下一页").click();
    await expect(peer.locator(".pdf-paper")).toHaveCount(0);
  } finally { await peer.close(); await request.delete(url); }
});

test("从第三页反向选择到首页，按页保存中间页文字并重开", async ({page, request}) => {
  const id = await uploadPdf(page);
  const url = pdfRoot + "/" + id;
  try {
    await btn(page, "跨页选取").click();
    await page.getByLabel("连续选取页数").selectOption("3");
    await expect(page.locator(".pdf-paper[data-ready=true] .pdf-text")).toHaveCount(3);
    await page.locator(".pdf-text").evaluateAll(nodes=>{
      const start = nodes[0]!.querySelector("span")!.firstChild!;
      const end = nodes[2]!.querySelector("span")!.firstChild!;
      window.getSelection()!.setBaseAndExtent(end,10,start,0);
      nodes[0]!.dispatchEvent(new PointerEvent("pointerup",{bubbles:true}));
    });
    await btn(page,"高亮").click();
    await expect(page.locator(".pdf-paper:has(.pdf-mark.highlight)")).toHaveCount(3);
    await page.reload();
    await expect(page.locator(".pdf-mark.highlight button")).toHaveCount(1);
    const {threads}=await (await request.get(url+"/reviews")).json();
    expect(threads).toHaveLength(3);
    expect(threads.find((t:{anchor:{pdf:{page:number}}})=>t.anchor.pdf.page===2).anchor.pdf.quote).toContain("Delivery");
  } finally { await request.delete(url); }
});

test("受限预览单页失败可重试，始终不请求原件", async ({ browser, page, request }) => {
  test.skip(process.env.OO_TRUST_USER_HEADER !== "1", "需本机多身份测试服务");
  const id = await uploadPdf(page);
  const url = pdfRoot + "/" + id;
  const peer = await browser.newPage({extraHTTPHeaders:{"x-oo-user":"preview-retry"}});
  try {
    expect((await request.put(url+"/collaborators/preview-retry",{data:{role:"viewer"}})).ok()).toBe(true);
    const policy = await (await request.get(url+"/security")).json();
    expect((await request.put(url+"/security",{data:{...policy,allowCopy:false}})).ok()).toBe(true);
    const requests:string[] = [];
    peer.on("request",r=>requests.push(new URL(r.url()).pathname));
    let failed = true;
    await peer.route("**/projection/pdf/1",route=>failed ? route.fulfill({status:503}) : route.continue());
    await peer.goto("/?doc="+id+"&shared=1");
    const retry = peer.getByRole("button",{name:"重新加载此页"});
    await expect(retry).toBeVisible();
    await expect(peer.locator(".pdf-host canvas")).toHaveCount(0);
    failed = false;
    await retry.click();
    await expect(peer.locator(".pdf-paper[data-ready=true] canvas")).toBeVisible();
    await expect(retry).toHaveCount(0);
    expect(requests.some(p=>p.endsWith("/source")||p.includes("/export/"))).toBe(false);
  } finally { await peer.close(); await request.delete(url); }
});
