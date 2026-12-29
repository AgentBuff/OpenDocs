// @vitest-environment jsdom
import { describe, it, expect, vi } from "vitest";
import {
  parseRichClipboard,
  type ClipboardImage,
} from "../src/interaction/richClipboard.js";

const table = (rows: string) => "<table>" + rows + "</table>";
const single = (content: string) => table("<tr><td>" + content + "</td></tr>");
const image = (name: string) =>
  '<img src="cid:' + name + '" alt="' + name + '">';
const nested = table(
  "<tr><td><b>甲🙂</b>" +
    image("前") +
    "<div>" +
    table(
      '<tr><td rowspan="2">乙</td><td>丙</td></tr><tr><td>' +
        image("内") +
        "</td></tr>",
    ) +
    "<em>尾</em>" +
    image("后") +
    "</div></td><td>" +
    image("旁") +
    '</td></tr><tr><td colspan="2">末行</td></tr>',
);
const asset = (item: ClipboardImage) => Promise.resolve("asset-" + item.alt);

describe("nested clipboard grids", () => {
  it("keeps text on either side, sibling spans, run offsets and source file order", async () => {
    const ask = vi.fn(() => true),
      resolve = vi.fn(asset);
    const [block] = await parseRichClipboard(nested, resolve, undefined, ask);
    expect(ask).toHaveBeenCalledExactlyOnceWith(4, true, 0);
    expect(resolve.mock.calls.map(([i]) => i.source)).toEqual([
      "cid:前",
      "cid:内",
      "cid:后",
      "cid:旁",
    ]);
    if (block.data.type !== "table") throw Error();
    const grid = block.data.data;
    expect(
      grid.rows.map((row) => row.cells.map((cell) => cell.content.text)),
    ).toEqual([
      ["甲🙂\ufffc", "", "\ufffc"],
      ["乙", "丙", ""],
      ["", "\ufffc", ""],
      ["尾\ufffc", "", ""],
      ["末行", "", ""],
    ]);
    expect(grid.rows[0].cells[0].content.runs[0]).toMatchObject({
      start: 0,
      end: 2,
      style: { bold: true },
    });
    expect(grid.rows[3].cells[0].content.runs[0].style.italic).toBe(true);
    expect(grid.rows[0].cells[2].images?.[0].assetId).toBe("asset-旁");
    expect(grid.rows[2].cells[1].images?.[0].assetId).toBe("asset-内");
    const row = (id: string) => grid.rows.findIndex((r) => r.id === id);
    const col = (id: string) => grid.columns.findIndex((c) => c.id === id);
    expect(
      grid.mergedRanges.map((m) => [
        row(m.startRowId),
        col(m.startColumnId),
        row(m.endRowId),
        col(m.endColumnId),
      ]),
    ).toEqual([
      [0, 0, 0, 1],
      [1, 0, 2, 0],
      [3, 0, 3, 1],
      [0, 2, 3, 2],
      [4, 0, 4, 2],
    ]);
  });
  it("stacks several child tables and expands a parent spanning rows and columns", async () => {
    const inner = table(
      "<tr><td>A</td><td>B</td></tr><tr><td>C</td><td>D</td></tr>",
    );
    const [block] = await parseRichClipboard(
      table(
        '<tr><td rowspan="2" colspan="2">' +
          single(inner) +
          single("E") +
          "</td><td>X</td></tr><tr><td>Y</td></tr>",
      ),
      asset,
    );
    if (block.data.type !== "table") throw Error();
    expect(
      block.data.data.rows.map((r) => r.cells.map((c) => c.content.text)),
    ).toEqual([
      ["A", "B", "X"],
      ["C", "D", "Y"],
      ["E", "", ""],
    ]);
    expect(block.data.data.mergedRanges).toHaveLength(2);
  });
  it("can cancel before uploading any image", async () => {
    const resolve = vi.fn(asset);
    await expect(
      parseRichClipboard(nested, resolve, undefined, () => false),
    ).rejects.toThrow("取消");
    expect(resolve).not.toHaveBeenCalled();
  });
  it.each([
    table(
      "<tr><td>" +
        table('<tr><td colspan="20">A</td></tr>') +
        "</td><td>B</td></tr>",
    ),
    single("X" + table("<tr><td>A</td></tr>".repeat(100))),
    single(table('<tr><td rowspan="3">A</td></tr>')),
    single('<table data-open-office-table="{}"><tr><td>X</td></tr></table>'),
    single(table("<caption>title</caption><tr><td>X</td></tr>")),
    Array.from({ length: 10 }).reduce<string>((s) => single(s), "too deep"),
  ])(
    "rejects invalid and over-limit expansion before resolving assets %#",
    async (html) => {
      const resolve = vi.fn(asset);
      await expect(
        parseRichClipboard(image("前") + html, resolve),
      ).rejects.toThrow("原文已保留");
      expect(resolve).not.toHaveBeenCalled();
    },
  );
  it("recognizes Office image dimensions and warns before converting floats to flow", async () => {
    const html =
      '<p><img style="float:right;width:72pt;height:1.27cm" alt="图" src="cid:foo"></p>';
    const ask = vi.fn(() => true);
    const [block] = await parseRichClipboard(html, asset, undefined, ask);
    expect(ask).toHaveBeenCalledExactlyOnceWith(0, false, 1);
    expect(block.data).toMatchObject({
      type: "image",
      data: { alt: "图", size: { width: 96, height: 48 } },
    });
  });
});

describe("Word VML picture alternatives", () => {
  const shape =
    '<v:shape id="image-one" style="position:absolute;width:72pt;height:36pt"><v:imagedata src="file:///image001.png" o:title="图例"/></v:shape>';
  const comment = "<!--[if gte vml 1]>" + shape + "<![endif]-->";
  it("uses the visible preview only once and recovers missing size and alternative text", async () => {
    const resolve = vi.fn(asset),
      ask = vi.fn(() => true);
    const [block] = await parseRichClipboard(
      '<p class="MsoNormal">' +
        comment +
        '<!--[if !vml]--><img v:shapes="image-one" src="cid:first"><!--[endif]--></p>',
      resolve,
      undefined,
      ask,
    );
    expect(ask).toHaveBeenCalledExactlyOnceWith(0, false, 1);
    expect(resolve).toHaveBeenCalledExactlyOnceWith({
      source: "cid:first",
      width: 96,
      height: 48,
      alt: "图例",
    });
    expect(block.data.type).toBe("image");
  });
  it.each([shape, comment])(
    "keeps a lone image at its inline offset %#",
    async (vml) => {
      const resolve = vi.fn(asset);
      const [block] = await parseRichClipboard(
        single("甲🙂" + vml + "乙"),
        resolve,
      );
      expect(resolve).toHaveBeenCalledExactlyOnceWith({
        source: "file:///image001.png",
        width: 96,
        height: 48,
        alt: "图例",
        inCell: true,
      });
      expect(block.data).toMatchObject({
        type: "table",
        data: {
          rows: [
            {
              cells: [
                {
                  content: { text: "甲🙂\ufffc乙" },
                  images: [{ assetId: "asset-图例" }],
                },
              ],
            },
          ],
        },
      });
    },
  );
  it.each([
    [
      "mso-position-horizontal-relative:text;mso-position-vertical-relative:paragraph",
      32,
      16,
    ],
    [
      "mso-position-horizontal-relative:page;mso-position-vertical-relative:margin",
      0,
      0,
    ],
    [
      "mso-position-horizontal-relative:column;mso-position-horizontal:center;mso-position-vertical-relative:text",
      0,
      16,
    ],
    ["", 0, 0],
  ])("uses flow offsets for Word anchors only (%s)", async (position, x, y) => {
    const html =
      comment.replace(
        "width:72pt",
        "margin-left:24pt;margin-top:1pc;width:72pt;" + position,
      ) +
      '<p><img v:shapes="image-one" src="cid:img" style="margin-left:900px"></p>';
    const [block] = await parseRichClipboard(html, asset);
    expect(block.data).toMatchObject({
      type: "image",
      data: {
        placement: { offsetX: x, offsetY: y },
        size: { width: 96, height: 48 },
      },
    });
  });
  it.each(["left", "right"] as const)("preserves %s wrap from HTML and square Word anchors", async side => {
    const text = side === "left" ? "right" : "left";
    const vml = comment.replace("position:absolute", "position:absolute;mso-position-horizontal-relative:column")
      .replace("</v:shape>", `<w10:wrap type="square" side="${text}"/></v:shape>`);
    for (const html of [`<img src="cid:test" style="float:${side}">`, `<img src="cid:test" align="${side}">`,
      vml + '<img v:shapes="image-one" src="cid:img">']) {
      const [body] = await parseRichClipboard(html, asset);
      expect(body.data).toMatchObject({ data: { placement: { wrapSide: side } } });
    }
  });
  it("bounds body icons without resizing table icons or accepting unsafe offsets", async () => {
    const icon =
      '<img src="cid:test" width="18" height="12" style="margin-left:10000px;margin-top:-100px">';
    const [body, table] = await parseRichClipboard(icon + single(icon), asset);
    expect(body.data).toMatchObject({
      type: "image",
      data: {
        size: { width: 36, height: 24 },
        placement: { offsetX: 0, offsetY: 0 },
      },
    });
    if (table.data.type !== "table") throw Error();
    expect(table.data.data.rows[0].cells[0].images).toMatchObject([
      { width: 18, height: 12 },
    ]);
  });
  it("keeps pictures before the first body element in source order", async () => {
    const resolve = vi.fn(asset);
    const blocks = await parseRichClipboard(
      comment + comment.replace("图例", "第二张") + "<p>正文</p>",
      resolve,
    );
    expect(resolve.mock.calls.map(([image]) => image.alt)).toEqual([
      "图例",
      "第二张",
    ]);
    expect(blocks.map((b) => b.kind.type)).toEqual([
      "image",
      "image",
      "paragraph",
    ]);
  });
  it("does not duplicate a preview when Word shape IDs are stripped", async () => {
    const resolve = vi.fn(asset);
    await parseRichClipboard(
      "<p>" +
        comment +
        '  <!--[if !vml]--><span><img src="cid:preview"></span><!--[endif]--></p>',
      resolve,
    );
    expect(resolve).toHaveBeenCalledExactlyOnceWith({
      source: "cid:preview",
      width: 96,
      height: 48,
      alt: "图例",
    });
  });
  it("rejects ambiguous previews and unrecognized image wrappers before upload", async () => {
    const resolve = vi.fn(asset);
    for (const html of [
      comment.replace("gte vml 1", "unknown"),
      "<p>" +
        comment +
        "<!--[if !vml]--><span>" +
        image("A") +
        image("B") +
        "</span><!--[endif]--></p>",
    ])
      await expect(
        parseRichClipboard(html + "<p>正文</p>", resolve),
      ).rejects.toThrow("原文已保留");
    expect(resolve).not.toHaveBeenCalled();
  });
  it("never fetches a hidden remote URL or silently replaces a selection with partial text", async () => {
    const resolve = vi.fn(asset);
    await expect(
      parseRichClipboard(
        "<p>段落" +
          comment.replace(
            "file:///image001.png",
            "https://example.invalid/hidden",
          ) +
          "</p>",
        resolve,
      ),
    ).rejects.toThrow("原文已保留");
    expect(resolve).not.toHaveBeenCalled();
  });
});

describe("RTF pictures bundled with clipboard HTML", () => {
  const png = String.raw`{\pict{\*\blipuid 123}\picw100\pngblip 89504e47
0d0a1a0a}`;
  const jpg = "{\\pict\\jpegblip ffd8ffdb}";
  const wrap = (body: string) => "{\\rtf1\\ansi " + body + "}";
  const html = single("前" + image("甲") + single(image("乙")));
  it("matches file bytes in source order and skips duplicate nonshppict fallback", async () => {
    const resolve = vi.fn(asset);
    await parseRichClipboard(html, resolve, undefined, undefined, false, {
      files: [],
      rtf: wrap("{\\*\\shppict" + png + "}{\\nonshppict" + jpg + "}" + jpg),
    });
    expect(
      resolve.mock.calls.map(([img]) => [
        img.alt,
        img.file?.type,
        img.file?.size,
      ]),
    ).toEqual([
      ["甲", "image/png", 8],
      ["乙", "image/jpeg", 4],
    ]);
  });
  it.each([
    png,
    png + png + jpg,
    png + jpg.slice(0, -1),
    png + jpg.replace("ffd8", "0000"),
    png + jpg.replace("ffdb", "ffdb0"),
    png + jpg.replace("jpegblip", "bin4"),
  ])("rejects ambiguous or damaged RTF before any upload %#", async (body) => {
    const resolve = vi.fn(asset);
    await expect(
      parseRichClipboard(html, resolve, undefined, undefined, false, {
        files: [],
        rtf: wrap(body),
      }),
    ).rejects.toThrow("原文已保留");
    expect(resolve).not.toHaveBeenCalled();
  });
  it("does not pair bytes by guessing when some images have other sources", async () => {
    const resolve = vi.fn(asset);
    await expect(
      parseRichClipboard(
        html.replace("cid:乙", "https://example.invalid/image"),
        resolve,
        undefined,
        undefined,
        false,
        { files: [], rtf: wrap(png) },
      ),
    ).rejects.toThrow("原文已保留");
    expect(resolve).not.toHaveBeenCalled();
  });
});

describe("Writer picture-only paragraphs", () => {
  const markup = (attrs = "", tail = "<br>") =>
    '<meta name="generator" content="LibreOffice 7.4.7.2 (Linux)"><p>开头</p><p>' +
    '<a name="bookmark"></a>\n<img src="file:///fixture.png" align="left" width="96" height="48" ' +
    attrs +
    ">\n" +
    tail +
    "\n</p><p>结尾</p>";
  const shape = String.raw`{\shp{\*\shpinst\shpwr2\shpwrk0\shpbypara\shpbyignore\shptop240\shpbottom960\shpbxcolumn\shpbxignore\shpleft480\shpright1920{\sp{\sn shapeType}{\sv 75}}{\sp{\sn wzDescription}{\sv \u22270\'3f\u20363\'3f}}{\sp{\sn wzName}{\sv }}{\sp{\sn pib}{\sv {\pict\pngblip 89504e470d0a1a0a}}}}}`;
  const parse = (html: string, body = shape, files: Blob[] = []) =>
    parseRichClipboard(html, asset, undefined, undefined, false, {
      files,
      rtf: "{\\rtf1\\ansi " + body + "}",
    });
  it("recovers the description and column/paragraph offsets of the matched RTF image without phantom rows", async () => {
    const blocks = await parse(markup());
    expect(blocks.map((b) => b.content?.text ?? b.kind.type)).toEqual([
      "开头",
      "image",
      "结尾",
    ]);
    expect(blocks[1].data).toMatchObject({
      data: { alt: "图例", placement: { offsetX: 32, offsetY: 16 } },
    });
  });
  it("keeps a right-aligned picture description without using its left inset", async () => {
    const html = markup().replace('align="left"', 'align="right"');
    const blocks = await parse(html);
    expect(blocks[1].data).toMatchObject({
      data: {
        alt: "图例",
        placement: { wrapSide: "right", offsetX: 0, offsetY: 16 },
      },
    });
  });
  it("keeps the description when positioning is ambiguous but leaves the HTML placement alone", async () => {
    const rtf = shape.replace("wzName", "posrelh");
    const html = markup().replace('align="left"', 'align="right"');
    const blocks = await parse(html, rtf);
    expect(blocks[1].data).toMatchObject({
      data: {
        alt: "图例",
        placement: { wrapSide: "right", offsetX: 0, offsetY: 0 },
      },
    });
    const authored = await parse(markup('alt="原说明"'), rtf);
    expect(authored[1].data).toMatchObject({ data: { alt: "原说明" } });
  });
  it("keeps authored HTML, inline text, extra breaks, and never assigns RTF metadata to supplied files", async () => {
    const blocks = await parse(
      markup(
        'alt="原说明" style="margin-left:6px;margin-top:9px"',
        "正文<br>下行",
      ),
    );
    expect(blocks.find((b) => b.kind.type === "image")?.data).toMatchObject({
      data: { alt: "原说明", placement: { offsetX: 6, offsetY: 9 } },
    });
    expect(blocks.map((b) => b.content?.text)).toContain("正文\n下行");
    const br = await parse(markup("", "<br><br>"));
    expect(br.some((b) => b.content?.text.includes("\n"))).toBe(true);
    const file = await parse(markup(), shape, [new Blob(["png"])]);
    expect(file.find((b) => b.kind.type === "image")?.data).toMatchObject({
      data: { alt: "", placement: { offsetX: 0, offsetY: 0 } },
    });
  });
  it.each([
    shape.replace("shpbxcolumn", "shpbxpage"),
    shape.replace("shpbypara", "shpbypage"),
    shape.replace("shpleft480", "shpleft-480"),
    shape.replace("shpright1920", "shpright2000"),
    shape.replace("shptop240", "shptop9999999999"),
    shape.replace("shapeType", "other"),
    shape.replace("wzName", "posrelh"),
  ])(
    "does not infer placement from ambiguous or unrepresentable coordinates %#",
    async (body) => {
      const blocks = await parse(markup(), body);
      expect(blocks[1].data).toMatchObject({
        data: { placement: { offsetX: 0, offsetY: 0 } },
      });
    },
  );
  it("does not interpret fields or malformed Unicode as an image description", async () => {
    for (const text of [
      "\\u-10179?",
      "{\\field hidden}",
      "\\u0?",
      "a".repeat(2049),
    ]) {
      const body = shape.replace("\\u22270\\'3f\\u20363\\'3f", text);
      const blocks = await parse(markup(), body);
      expect(blocks[1].data).toMatchObject({ data: { alt: "" } });
    }
  });
  it("does not carry the shape metadata over to the following picture", async () => {
    const html = markup().replace(
      "<p>结尾",
      '<img src="cid:second" align="left" width="96" height="48"><p>结尾',
    );
    const blocks = await parse(
      html,
      shape + "{\\pict\\pngblip 89504e470d0a1a0a}",
    );
    expect(blocks[2].data).toMatchObject({
      data: { alt: "", placement: { offsetX: 0, offsetY: 0 } },
    });
  });
});

describe("WPS and Word paragraph markers", () => {
  const marker = '<span style="mso-spacerun:yes"><o:p>&nbsp;</o:p></span>';
  const paragraph = (s: string) => '<p class="MsoNormal">' + s + "</p>";
  const contents = async (html: string) =>
    (await parseRichClipboard(html, asset)).map(b => b.content?.text ?? b.kind.type);

  it("matches DOCX blank paragraphs around a pasted table without adding a space", async () => {
    const html = paragraph(marker.replace("&nbsp;", "")) + single("正文") + paragraph("尾段") + paragraph(marker);
    expect(await contents(html)).toEqual(["", "table", "尾段", ""]);
  });
  it("drops only the Office end marker after a picture, keeping authored text and spaces", async () => {
    const html = paragraph(image("测试") + marker) + paragraph("&nbsp;") +
      paragraph("甲&nbsp;" + marker) + paragraph("<o:p>乙</o:p>");
    expect(await contents(html)).toEqual(["image", "\u00a0", "甲\u00a0", "乙"]);
  });
  it("keeps non-placeholder content, including explicit repeated spaces", async () => {
    expect(await contents(paragraph("<o:p>&nbsp;&nbsp;</o:p>"))).toEqual(["\u00a0\u00a0"]);
    expect(await contents(paragraph("<o:p><b>丙</b></o:p>"))).toEqual(["丙"]);
  });
});
