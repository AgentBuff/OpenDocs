import {
  test,
  expect,
  type Page,
  type APIRequestContext,
} from "@playwright/test";
import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import { mediaPng } from "../support/mediaFixture.js";

async function withFile(
  page: Page,
  request: APIRequestContext,
  html: string,
  hasPictures: boolean,
  options: {
    warning?: string;
    expectedCellImages?: number;
    native?: boolean;
    rtf?: string;
    roundTrip?: boolean | "picture";
    rightWrap?: boolean;
  } = {},
) {
  const created = await request.post("/api/artifacts", {
    data: { kind: "document", title: "Office 图文粘贴" },
  });
  expect(created.status()).toBe(201);
  const { id } = await created.json();
  const url = "/api/artifacts/" + id;
  try {
    const read = async (endpoint = url) => {
      const { artifact } = (await (
        await request.get(endpoint + "/snapshot")
      ).json()) as SnapshotEnvelope;
      if (artifact.payload.kind !== "document") throw new Error("文档类型错误");
      const model = artifact.payload.data;
      return model.root.map((id) => model.blocks.find((b) => b.id === id)!);
    };
    await page.goto("/?doc=" + id);
    const rows = page.locator(".block-row__content");
    await rows.first().click();
    await page.keyboard.type("abc");
    await page.keyboard.press("Enter");
    await page.keyboard.type("def");
    const saved = () =>
      expect(page.locator(".editor__status")).toHaveText("所有更改已保存");
    await expect(rows).toHaveText(["abc", "def"]);
    await saved();
    const initial = await read();
    const uploads: string[] = [];
    page.on("request", (req) => {
      if (req.method() === "POST" && req.url().includes(url + "/assets"))
        uploads.push(req.url());
    });
    const paste = async (accept = true) => {
      let message = "";
      if (hasPictures)
        page.once("dialog", (d) => {
          message = d.message();
          return accept ? d.accept() : d.dismiss();
        });
      await rows.evaluateAll(
        (els, { html, png, rtf, native }) => {
          const text = (el: Element) =>
            document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode()!;
          window
            .getSelection()!
            .setBaseAndExtent(text(els[1]), 2, text(els[0]), 1);
          document.dispatchEvent(new Event("selectionchange"));
          if (native) {
            const data = new DataTransfer();
            data.setData("text/html", html);
            if (rtf) data.setData("text/rtf", rtf);
            if (png)
              data.items.add(
                new File([new Uint8Array(png)], "image001.png", {
                  type: "image/png",
                }),
              );
            els[0].dispatchEvent(
              new ClipboardEvent("paste", {
                clipboardData: data,
                bubbles: true,
                cancelable: true,
              }),
            );
            return;
          }
          Object.defineProperty(navigator, "clipboard", {
            configurable: true,
            value: {
              read: async () => [
                new ClipboardItem({
                  "text/html": new Blob([html], { type: "text/html" }),
                  ...(rtf
                    ? { "text/rtf": new Blob([rtf], { type: "text/rtf" }) }
                    : {}),
                }),
              ],
            },
          });
          els[0].dispatchEvent(
            new MouseEvent("contextmenu", {
              bubbles: true,
              cancelable: true,
              clientX: 240,
              clientY: 260,
            }),
          );
        },
        {
          html,
          native: options.native,
          rtf: options.rtf,
          png: options.native && !options.rtf ? Array.from(mediaPng) : null,
        },
      );
      if (!options.native)
        await page.getByRole("menuitem", { name: "粘贴", exact: true }).click();
      if (options.warning)
        await expect.poll(() => message).toContain(options.warning);
      if (!accept) {
        await expect(rows).toHaveText(["abc", "def"]);
        expect(uploads).toEqual([]);
        return read();
      }
      await expect(page.getByText(/结尾/).first()).toBeVisible();
      await saved();
      return read();
    };
    if (options.warning) {
      expect(await paste(false)).toEqual(initial);
      await expect(page.getByRole("menu", { name: "文档右键菜单" })).toHaveCount(0);
    }
    const pasted = await paste();
    if (options.warning) expect(uploads).toHaveLength(1);
    await page.keyboard.press("ControlOrMeta+z");
    await expect(rows).toHaveText(["abc", "def"]);
    await saved();
    expect(await read()).toEqual(initial);
    await page.keyboard.press("ControlOrMeta+Shift+z");
    await expect(page.getByText(/结尾/).first()).toBeVisible();
    await saved();
    await page.reload();
    await expect(page.getByText(/结尾/).first()).toBeVisible();
    expect(await read()).toEqual(pasted);
    if (options.roundTrip) {
      const exported = await request.get(url + "/export/docx");
      expect(exported.ok()).toBe(true);
      const buffer = await exported.body();
      const mimeType =
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      const name =
        options.roundTrip === "picture"
          ? options.rightWrap ? "right-picture.docx" : "flow-picture.docx"
          : "nested-clipboard.docx";
      await test.info().attach(name, {
        body: buffer,
        contentType: mimeType,
      });
      const imported = await request.post("/api/artifacts/import", {
        multipart: {
          file: { name, buffer, mimeType },
        },
      });
      expect(imported.ok(), await imported.text()).toBe(true);
      const copy = "/api/artifacts/" + (await imported.json()).id;
      try {
        const grid = (blocks: typeof pasted) => {
          const table = blocks.find((b) => b.data.type === "table")?.data;
          if (table?.type !== "table") throw Error("缺少表格");
          const { columns, rows, mergedRanges } = table.data;
          return {
            cells: rows.map((r) =>
              r.cells.map((c) => [c.content.text, c.images?.length ?? 0]),
            ),
            spans: mergedRanges
              .map((m) => [
                rows.findIndex((r) => r.id === m.startRowId),
                columns.findIndex((c) => c.id === m.startColumnId),
                rows.findIndex((r) => r.id === m.endRowId),
                columns.findIndex((c) => c.id === m.endColumnId),
              ])
              .sort(),
          };
        };
        if (options.roundTrip === "picture") {
          const layout = (blocks: typeof pasted) =>
            blocks.map((b) => {
              if (b.data.type !== "image")
                return b.content?.text ?? b.kind.type;
              const { alt, size, placement } = b.data.data;
              return { alt, size, placement };
            });
          expect(layout(await read(copy))).toEqual(layout(pasted));
        } else expect(grid(await read(copy))).toEqual(grid(pasted));
      } finally {
        await request.delete(copy);
      }
    }
    // The open tab receives a deletion event as soon as the fixture is removed.
    // Inspect the rendered images while the document and its assets still exist.
    if (options.expectedCellImages !== undefined) {
      await expect(page.locator(".block-table__cell img")).toHaveCount(options.expectedCellImages);
    }
    if (options.roundTrip === "picture") {
      const figure = page.locator(".block-image");
      if (options.rightWrap)
        await expect(figure).toHaveAttribute("data-frame-wrap", "right");
      else await expect(figure).toHaveCSS("margin-left", "32px");
      await expect(figure).toHaveCSS("margin-top", "26px");
      await expect(figure.locator("img").first()).toHaveAttribute("alt", "图例");
    }
    return pasted;
  } finally {
    await request.delete(url);
  }
}

test("外部 Office 表格反选粘贴时去除源文件缩进和图片后软换行，保留两张图、正文及显式换行", async ({
  page,
  request,
}) => {
  const picture =
    '<img src="data:image/png;base64,' +
    mediaPng.toString("base64") +
    '" width="60" height="30"/>';
  const blocks = await withFile(
    page,
    request,
    `<meta name="generator" content="LibreOffice"><body><p>开头</p>
 <table>
   <tr>
     <td><p><a name="label"></a>
         <b>甲🙂</b>${picture}
中${picture}
尾</p>
     </td>
     <td><p>乙<br/>
丙</p>
     </td>
   </tr>
 </table>
 <p><a name="end"></a>
结尾</p></body>`,
    true,
  );
  expect(blocks.map((b) => b.content?.text ?? b.kind.type)).toEqual([
    "a",
    "开头",
    "table",
    "结尾",
    "f",
  ]);
  const grid = blocks[2]!.data;
  if (grid.type !== "table") throw Error("缺少表格");
  const [first, second] = grid.data.rows[0]!.cells;
  expect(first!.content.text).toBe("甲🙂\ufffc中\ufffc尾");
  expect(first!.images).toHaveLength(2);
  expect(first!.content.runs[0]).toMatchObject({
    start: 0,
    end: 2,
    style: { bold: true },
  });
  expect(second!.content.text).toBe("乙\n丙");
});

test("Word 缩进不新增段落，跨样式英文保留分词，中文、预格式与不换行空格不丢失", async ({
  page,
  request,
}) => {
  const blocks = await withFile(
    page,
    request,
    `<p class="MsoNormal">Hello
  <b>world</b></p>
 <p>你
 好&nbsp;朋友</p>
 <p><span style="white-space: pre-wrap">  A\tB  </span>结尾</p>`,
    false,
  );
  expect(blocks.map((b) => b.content?.text)).toEqual([
    "aHello world",
    "你好\u00a0朋友",
    "  A\tB  结尾f",
  ]);
});

test("跨段粘贴嵌套表格可取消，展开后的图文和合并区域可撤销并经 DOCX 回读", async ({
  page,
  request,
}) => {
  const blocks = await withFile(
    page,
    request,
    '<p class="MsoNormal">开头</p><table><tr><td><b>上层🙂</b><table><tr><td rowspan="2">内左</td><td>内右</td></tr><tr><td><img alt="图例" src="data:image/png;base64,' +
      mediaPng.toString("base64") +
      '"></td></tr></table><i>下层</i></td><td>相邻外格</td></tr><tr><td colspan="2">末行</td></tr></table><p>结尾</p>',
    true,
    { warning: "嵌套表格", roundTrip: true, expectedCellImages: 1 },
  );
  expect(blocks.map((b) => b.content?.text ?? b.kind.type)).toEqual([
    "a",
    "开头",
    "table",
    "结尾",
    "f",
  ]);
  const table = blocks[2].data;
  if (table.type !== "table") throw Error("缺少表格");
  expect(
    table.data.rows.map((row) => row.cells.map((cell) => cell.content.text)),
  ).toEqual([
    ["上层🙂", "", "相邻外格"],
    ["内左", "内右", ""],
    ["", "\ufffc", ""],
    ["下层", "", ""],
    ["末行", "", ""],
  ]);
  expect(table.data.mergedRanges).toHaveLength(5);
  expect(table.data.rows[2].cells[1].images).toMatchObject([{ alt: "图例" }]);
});

for (const native of [true, false]) {
  test(
    (native ? "原生粘贴随附 PNG" : "右键粘贴随附 RTF") +
      " 保留 Word 图片的尺寸、相对偏移和说明，取消不上传，重开及 DOCX 回读一致",
    async ({ page, request }) => {
      const blocks = await withFile(
        page,
        request,
        '<p class="MsoNormal">开头</p><!--[if gte vml 1]><v:shape id="image-one" style="position:absolute;width:72pt;height:36pt;margin-left:24pt;margin-top:12pt;mso-position-horizontal-relative:column;mso-position-vertical-relative:text"><v:imagedata src="file:///image001.png" o:title="图例"/></v:shape><![endif]--><p>结尾</p>',
        true,
        {
          warning: "浮动图片",
          native,
          roundTrip: "picture",
          rtf: native
            ? undefined
            : "{\\rtf1\\ansi {\\pict\\pngblip " +
              mediaPng.toString("hex") +
              "}}",
        },
      );
      expect(blocks.map((b) => b.content?.text ?? b.kind.type)).toEqual([
        "a",
        "开头",
        "image",
        "结尾",
        "f",
      ]);
      expect(blocks[2].data).toMatchObject({
        type: "image",
        data: {
          alt: "图例",
          size: { width: 96, height: 48 },
          placement: { offsetX: 32, offsetY: 16 },
        },
      });
    },
  );
}

for (const native of [true, false]) {
  test(
    (native ? "键盘" : "右键") +
      "粘贴 Writer 临时文件引用时，从同一份 RTF 恢复两张行内图片",
    async ({ page, request }) => {
      const pict =
        "{\\pict{\\*\\picprop{\\sp{\\sn wzName}{\\sv image}}}\\picw120\\pich60\\pngblip\n" +
        mediaPng.toString("hex") +
        "\n}";
      const blocks = await withFile(
        page,
        request,
        '<p class="MsoNormal">开头</p><table><tr><td>图<img src="file:///image1.png" alt="甲">中<img src="file:///image2.png" alt="乙">尾</td></tr></table><p>结尾</p>\0',
        true,
        { native, expectedCellImages: 2, rtf: "{\\rtf1\\ansi " + pict + pict + "}" },
      );
      const table = blocks[2].data;
      if (table.type !== "table") throw Error("缺少表格");
      const cell = table.data.rows[0].cells[0];
      expect(cell.content.text).toBe("图\ufffc中\ufffc尾");
      expect(cell.images?.map((pic) => pic.alt)).toEqual(["甲", "乙"]);
    },
  );
}

for (const native of [true, false]) {
  test(
    (native ? "原生粘贴" : "右键粘贴") +
      " Writer 右浮图保留 RTF 说明、环绕与纵向偏移，重开和 DOCX 回读一致",
    async ({ page, request }) => {
      const html =
        '<meta name="generator" content="LibreOffice"><p>开头</p>' +
        '<p><a name="bookmark"></a><img src="file:///fixture.png" align="right" width="96" height="48"><br></p><p>结尾</p>';
      const rtf =
        "{\\rtf1\\ansi {\\shp{\\*\\shpinst\\shpwr2\\shpwrk1\\shpbypara\\shptop240\\shpbottom960" +
        "\\shpbxcolumn\\shpleft480\\shpright1920{\\sp{\\sn shapeType}{\\sv 75}}" +
        "{\\sp{\\sn wzDescription}{\\sv \\u22270?\\u20363?}}" +
        "{\\sp{\\sn pib}{\\sv {\\pict\\pngblip " + mediaPng.toString("hex") + "}}}}}}";
      const blocks = await withFile(page, request, html, true, {
        warning: "浮动图片",
        native,
        roundTrip: "picture",
        rightWrap: true,
        rtf,
      });
      expect(blocks.map((b) => b.content?.text ?? b.kind.type)).toEqual([
        "a", "开头", "image", "结尾", "f",
      ]);
      expect(blocks[2].data).toMatchObject({
        type: "image",
        data: {
          alt: "图例",
          size: { width: 96, height: 48 },
          placement: { wrapSide: "right", offsetX: 0, offsetY: 16 },
        },
      });
    },
  );
}
