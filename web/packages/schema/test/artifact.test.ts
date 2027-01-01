import { describe, expect, it } from "vitest";

import { parseDocumentReferences, CURRENT_SCHEMA_VERSION, defaultImageTransform, parseInlineStyle, parseCommitResult, parseSnapshot, type DocumentCommand, type TableCellImage, type MindmapModel, type SnapshotEnvelope } from "../src/artifact.js";

it("validates character enclosures and their grouping at the snapshot boundary", () => {
  const value = {shape:"diamond",size:"shrink",pair:true};
  expect(parseInlineStyle({enclosure:value}).enclosure).toEqual(value);
  for (const enclosure of [1,[],{}, {...value,shape:"hexagon"},{...value,size:0},{...value,pair:null},{...value,html:"bad"}])
    expect(() => parseInlineStyle({enclosure})).toThrow(/enclosure/);
});

it("keeps one phonetic reading per character and rejects malformed runs", () => {
  expect(parseInlineStyle({ phonetic: "zhōng" }).phonetic).toBe("zhōng");
  for (const phonetic of ["", 2, "nǐ hǎo", "\u0085", "\ufeff", "a".repeat(25)]) {
    expect(() => parseInlineStyle({ phonetic })).toThrow(/phonetic/);
  }
});

function paragraphSnapshot(): SnapshotEnvelope {
  return {
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact",
      schemaVersion: CURRENT_SCHEMA_VERSION,
      artifactId: "doc-1",
      revision: 3,
      kind: "document",
      payload: {
        kind: "document",
        data: {
          root: ["p-1"],
          blocks: [
            {
              id: "p-1",
              kind: { type: "paragraph" },
              presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
              content: { text: "hello", runs: [] },
              children: [],
              data: { type: "none" },
            },
          ],
          pageSetup: null,
          references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] },
        },
      },
    },
  };
}

describe("Artifact snapshot boundary", () => {
  it("preserves explicit blank-document justification without restyling old paragraphs", () => {
    const snap = paragraphSnapshot();
    if (snap.artifact.payload.kind !== "document") throw Error("need a document");
    const p = snap.artifact.payload.data.blocks[0]!.presentation;
    Object.assign(p, { align: "justify", spacingBefore: 4, spacingAfter: 4, wordBreak: false });
    expect(parseSnapshot(snap)).toStrictEqual(snap);
    Reflect.deleteProperty(p, "align");
    const parsed = parseSnapshot(snap);
    if (parsed.artifact.payload.kind !== "document") throw Error("need a document");
    expect(parsed.artifact.payload.data.blocks[0]!.presentation.align).toBe("left");
  });

  it("preserves signed margins, automatic and line-relative gaps while rejecting malformed measures", () => {
    const snap = paragraphSnapshot();
    if (snap.artifact.payload.kind !== "document") throw Error("need a document");
    const p = snap.artifact.payload.data.blocks[0]!.presentation;
    const legal = { indentStart: -1.25, indentEnd: -0.25, spacingAfter: "auto", spacingBefore: {lineHundredths: 6250} };
    Object.assign(p, legal);
    expect(parseSnapshot(snap)).toStrictEqual(snap);
    for (const bad of [{indentStart: 20.01},{indentEnd:-21},{indentStart:"3"},{spacingBefore:-0.5},{spacingAfter:null},
      {spacingBefore:{lineHundredths:6251}}, {spacingAfter:{lineHundredths:2.1}}, {spacingBefore:{lineHundredths:25,px:2}}, {spacingAfter:"AUTO"}]) {
      Object.assign(p, legal, bad);
      expect(() => parseSnapshot(snap)).toThrow();
    }
  });
  it("decodes line alignment without conflating it with horizontal or script alignment", () => {
    const snap = paragraphSnapshot();
    if (snap.artifact.payload.kind !== "document") throw new Error("expected document");
    const p = snap.artifact.payload.data.blocks[0]!.presentation;
    for (const mode of ["top", "center", "baseline", "bottom", "auto"] as const) {
      p.textAlignment = mode;
      expect(parseSnapshot(snap)).toStrictEqual(snap);
    }
    for (const bad of [true, 2, null, "middle", "super", "left", ["top"]]) {
      Object.assign(p, {textAlignment:bad});
      expect(() => parseSnapshot(snap)).toThrow("textAlignment");
    }
  });
  it("keeps an explicit body override distinct from inheritance and bounds the outline depth", () => {
    const snap = paragraphSnapshot();
    if (snap.artifact.payload.kind !== "document") throw new Error("expected document");
    const p = snap.artifact.payload.data.blocks[0]!.presentation;
    for (const outlineLevel of [0, 1, 9]) {
      p.outlineLevel = outlineLevel;
      expect(parseSnapshot(snap)).toStrictEqual(snap);
    }
    for (const bad of [-1, 10, 1.5, "1", true, null]) {
      Object.assign(p, { outlineLevel: bad });
      expect(() => parseSnapshot(snap)).toThrow("outlineLevel");
    }
  });
  it("validates physical line height, multiples and paragraph settings independently", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const block = snapshot.artifact.payload.data.blocks[0]!;
    const read = (lineHeight: unknown, keepNext: unknown = true) => {
      Object.assign(block.presentation, {lineHeight, keepNext, kinsoku: false, widowControl: true});
      return parseSnapshot(snapshot);
    };
    for (const line of [0.1, 10, {rule:"exact",twips:1}, {rule:"atLeast",twips:31680}]) {
      expect(read(line)).toEqual(snapshot);
    }
    for (const bad of [0, 10.1, null, {rule:"auto",twips:240}, {rule:"exact",twips:0}, {rule:"exact",twips:20.5},
      {rule:"atLeast",twips:31681}, {rule:"exact",twips:20,px:1}]) expect(() => read(bad)).toThrow();
    expect(() => read(1, 1)).toThrow();
  });
  it("accepts all nine heading levels and rejects values outside the document outline", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const block = snapshot.artifact.payload.data.blocks[0]!;
    for (let level = 1; level <= 9; level++) {
      block.kind = { type: "heading", level };
      expect(() => parseSnapshot(snapshot)).not.toThrow();
    }
    for (const level of [0, 9.5, 10]) {
      block.kind = { type: "heading", level };
      expect(() => parseSnapshot(snapshot)).toThrow();
    }
  });

  it("validates the attachment metadata and leaf shape before loading a snapshot", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const block = snapshot.artifact.payload.data.blocks[0]!;
    block.kind = { type: "attachment" };
    block.content = null;
    const metadata = { assetId: "asset-1", fileName: "报告📎.pdf", size: 37 };
    block.data = { type: "attachment", data: metadata };
    expect(parseSnapshot(snapshot)).toEqual(snapshot);
    for (const patch of [{ assetId: " " }, { fileName: " " }, { fileName: "a/b" }, { fileName: "a\\b" },
      { fileName: "bad\nname" }, { fileName: "a".repeat(256) }, { fileName: ".." }, { size: -1 }, { size: 0 }, { size: 2.5 },
      { size: Number.MAX_SAFE_INTEGER + 1 }, { unexpected: true }]) {
      block.data = { type: "attachment", data: { ...metadata, ...patch } };
      expect(() => parseSnapshot(snapshot)).toThrow();
    }
    block.data = { type: "attachment", data: metadata };
    block.content = { text: "text", runs: [] };
    expect(() => parseSnapshot(snapshot)).toThrow(/附件/);
    block.content = null;
    block.children = ["child"];
    expect(() => parseSnapshot(snapshot)).toThrow(/附件/);
    block.children = [];
    block.data = { type: "none" };
    expect(() => parseSnapshot(snapshot)).toThrow(/attachment/);
  });

  it("accepts a valid document tree", () => {
    expect(parseSnapshot(paragraphSnapshot())).toEqual(paragraphSnapshot());
  });

  it("rejects a kind mismatch before the editor sees it", () => {
    const snapshot = structuredClone(paragraphSnapshot());
    Object.defineProperty(snapshot.artifact, "kind", { value: "spreadsheet", writable: true });
    expect(() => parseSnapshot(snapshot)).toThrow("kind 不匹配");
  });

  it("rejects orphan blocks and cycles", () => {
    const orphan = structuredClone(paragraphSnapshot());
    if (orphan.artifact.payload.kind !== "document") throw new Error("expected document payload");
    orphan.artifact.payload.data.blocks.push({
      id: "orphan",
      kind: { type: "paragraph" },
      presentation: { align: "left", list: null, indentStart: 0, indentEnd: 0, firstLineIndent: 0, hangingIndent: 0, spacingBefore: 0, spacingAfter: 0, lineHeight: 1, namedStyle: null, pageBreakBefore: false, keepLines: false, wordBreak: false },
      content: { text: "", runs: [] },
      children: [],
      data: { type: "none" },
    });
    expect(() => parseSnapshot(orphan)).toThrow("root 可达树");

    const cycle = structuredClone(paragraphSnapshot());
    if (cycle.artifact.payload.kind !== "document") throw new Error("expected document payload");
    cycle.artifact.payload.data.blocks[0].children = ["p-1"];
    expect(() => parseSnapshot(cycle)).toThrow("存在环");
  });

  it("preserves an unknown future block kind", () => {
    const snapshot = structuredClone(paragraphSnapshot());
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const blocks = snapshot.artifact.payload.data.blocks;
    const futureKind = {
      type: "future.databaseView",
      provider: "example",
      config: { columns: ["name", "status"] },
    };
    blocks[0].kind = futureKind;
    blocks[0].data = { type: "extension", data: { typeId: "future.databaseView", raw: futureKind } };
    const parsed = parseSnapshot(snapshot);
    if (parsed.artifact.payload.kind !== "document") throw new Error("expected document payload");
    expect(parsed.artifact.payload.data.blocks[0].kind).toEqual(futureKind);
  });

  it("rejects invalid rich text ranges", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    snapshot.artifact.payload.data.blocks[0].content = {
      text: "你好",
      runs: [{ start: 1, end: 3, style: plainInlineStyle() }],
    };
    expect(() => parseSnapshot(snapshot)).toThrow("区间无效");
  });

  it("rejects retired inline attrs and unknown style fields", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    snapshot.artifact.payload.data.blocks[0].content = {
      text: "x",
      runs: [{ start: 0, end: 1, attrs: {} } as never],
    };
    expect(() => parseSnapshot(snapshot)).toThrow("旧 attrs");
    snapshot.artifact.payload.data.blocks[0].content = {
      text: "x",
      runs: [{ start: 0, end: 1, style: { ...plainInlineStyle(), unknown: true } } as never],
    };
    expect(() => parseSnapshot(snapshot)).toThrow("不是受支持");
  });

  it("validates caption chapter levels and separators", () => {
    const caption = {id:"cap", blockId:"p1",targetBlockId:"p2",label:"图",chapterLevel:1,chapterSeparator:".",hideLabel:true};
    const parse = (patch:object) => parseDocumentReferences({bookmarks:[],crossReferences:[],captions:[{...caption,...patch}]});
    expect(parse({}).captions[0]).toEqual(caption);
    for (const patch of [{chapterLevel:10},{chapterLevel:0},{chapterLevel:null},{chapterSeparator:"?"},{hideLabel:1}])
      expect(() => parse(patch)).toThrow();
  });

  it("rejects invalid Word format attributes at the network boundary", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    snapshot.artifact.payload.data.blocks[0].presentation = { ...snapshot.artifact.payload.data.blocks[0].presentation, align: "diagonal" as never };
    expect(() => parseSnapshot(snapshot)).toThrow("align 无效");
    snapshot.artifact.payload.data.blocks[0].content = {
      text: "hello",
      runs: [{ start: 0, end: 5, style: { ...plainInlineStyle(), fontSize: 1024 } }],
    };
    expect(() => parseSnapshot(snapshot)).toThrow("fontSize");
  });

  it("validates nine-level definitions, marker exclusivity, placeholders and typography", () => {
    const snapshot=paragraphSnapshot();
    if(snapshot.artifact.payload.kind!=="document") throw new Error("document expected");
    const p=snapshot.artifact.payload.data.blocks[0].presentation;
    const levels=Array.from({length:9},(_,i)=>({format:"decimal" as const,pattern:"%"+(i+1)+".",align:"left" as const,suffix:"tab" as const,start:1,indent:i*336,textIndent:i*336+336,legal:false,bold:false,italic:false}));
    p.list={kind:"ordered",level:0,levels,continuePrevious:true};
    expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({data:{blocks:[{presentation:p}]}});
    for(const props of [{continuePrevious:"true"},{marker:"circled"},{kind:"bullet"},{level:9},{levels:levels.slice(1)}, ...[{pattern:"%2."},{pattern:"%0"},{tab:1,suffix:"space"},{color:"#ccc"},{font:"url(x)"},{sizePt:100},{start:-1},{indent:99999},{legal:1},{format:"x"}].map(patch=>({levels:[{...levels[0],...patch},...levels.slice(1)]}))]){
      p.list=Object.assign({kind:"ordered" as const,level:0,levels},props);
      expect(()=>parseSnapshot(snapshot)).toThrow("list");
    }
    p.list=null;
    snapshot.artifact.schemaVersion=21;
    expect(()=>parseSnapshot(snapshot)).toThrow("schema");
  });

  it("requires a typed marker for each list kind and rejects unmigrated snapshots", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const presentation = snapshot.artifact.payload.data.blocks[0].presentation;
    for (const [kind, marker] of [["ordered", "chinese"], ["bullet", "diamond"]] as const) {
      presentation.list = { kind, level: 1, marker };
      expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({ data: { blocks: [{ presentation }] } });
      for (const invalid of [kind === "ordered" ? "star" : "circled", "custom", 1, {}]) {
        Object.assign(presentation.list, { marker: invalid });
        expect(() => parseSnapshot(snapshot)).toThrow("marker");
      }
    }
    presentation.list = { kind: "ordered", level: 0 };
    snapshot.artifact.schemaVersion = 13;
    expect(() => parseSnapshot(snapshot)).toThrow();
  });

  it("checks document-wide column presets, paper color and watermark bounds and rejects v17", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("document expected");
    const page = snapshot.artifact.payload.data.pageSemantics;
    const watermark = { text: "内部 & 审阅", opacity: 0.14, color: "#C43D4B", density: "dense" as const };
    for (const columns of ["single", "two", "three", "left", "right"] as const) {
      page.appearance = { columns, shading: "#EDF7EE", watermark };
      expect(parseSnapshot(snapshot)).toMatchObject({ artifact: { payload: { data: { pageSemantics: page } } } });
    }
    page.appearance = {columns:{custom:{widths:[25,35,40],gapTwips:360,separator:false}},shading:"#FFFFFF",watermark:null};
    expect(parseSnapshot(snapshot)).toMatchObject({artifact:{payload:{data:{pageSemantics:page}}}});
    const good = page.appearance!;
    for (const invalid of [
      ...[{widths:[5,95,0]},{widths:[10,50,0]},{widths:[25,25,25,25]},{widths:[33.5,66.5,0]},
         {gapTwips:-1},{gapTwips:1441},{separator:1},{unknown:true}].map(patch=>({
           columns:{custom:{widths:[50,50,0],gapTwips:360,separator:true,...patch}}
         })),
      { columns: "wide" }, { shading: "#ffff" }, { extra: 42 },
      ...[{ text: " " }, { text: "a".repeat(21) }, { text: "a\nb" }, { opacity: 0.4 }, { opacity: 0.05 },
        { color: "url(test)" }, { density: "auto" }].map(patch => ({ watermark: { ...watermark, ...patch } }))]) {
      page.appearance = Object.assign({ ...good }, invalid);
      expect(() => parseSnapshot(snapshot)).toThrow(/appearance/);
    }
    page.appearance = good;
    snapshot.artifact.schemaVersion = 19;
    expect(() => parseSnapshot(snapshot)).toThrow();
    snapshot.artifact.schemaVersion = 18;
    expect(() => parseSnapshot(snapshot)).toThrow();
    snapshot.artifact.schemaVersion = 17;
    expect(() => parseSnapshot(snapshot)).toThrow();
  });

  it("validates character shading separately from highlight and rejects v14 online", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const style = { ...plainInlineStyle(), highlight: "#ffff00", shading: "#0066aa" };
    const content = snapshot.artifact.payload.data.blocks[0].content!;
    content.runs = [{ start: 0, end: 5, style }];
    expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({ data: { blocks: [{ content: { runs: [{ style }] } }] } });
    for (const shading of ["url(example)", "red", "#12345", "", 3, {}]) {
      Object.assign(style, { shading });
      expect(() => parseSnapshot(snapshot)).toThrow("shading");
    }
    content.runs[0].style = plainInlineStyle();
    snapshot.artifact.schemaVersion = 16;
    expect(() => parseSnapshot(snapshot)).toThrow();
    snapshot.artifact.schemaVersion = 15;
    expect(() => parseSnapshot(snapshot)).toThrow();
    snapshot.artifact.schemaVersion = 14;
    expect(() => parseSnapshot(snapshot)).toThrow();
  });

  it("checks automatic tab intervals and strictly ordered typed paragraph stops", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const { pageSemantics, blocks } = snapshot.artifact.payload.data;
    const stop = { positionTwips: 1440, align: "decimal" as const, leader: "middleDot" as const };
    blocks[0].presentation.tabStops = [stop];
    pageSemantics.defaultTabStopTwips = 480;
    expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({data: {pageSemantics: {defaultTabStopTwips:480}, blocks:[{presentation:{tabStops:[stop]}}]}});
    for (const n of [0, 0.5, 31681]) {
      pageSemantics.defaultTabStopTwips = n;
      expect(() => parseSnapshot(snapshot)).toThrow("defaultTabStopTwips");
    }
    pageSemantics.defaultTabStopTwips = 420;
    for (const invalid of [[stop,stop], [stop,{...stop,positionTwips:1}], [{...stop,leader:"dots"}], [{...stop,align:"bar"}], [{...stop,positionTwips:0}], [{...stop,other:true}], Array(65).fill(stop)]) {
      Object.assign(blocks[0].presentation, {tabStops:invalid});
      expect(() => parseSnapshot(snapshot)).toThrow("tabStops");
    }
  });

  it("validates page grids and preserves independent opt-outs", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const data = snapshot.artifact.payload.data;
    const grid = { linePitchTwips: 480, charSpace: -2048 };
    data.pageSetup = { grid, width: 600, height: 800, marginLeft: 72, marginRight: 72, marginTop: 72, marginBottom: 72 };
    data.blocks[0].presentation.snapToGrid = false;
    expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({ data: { pageSetup: {grid}, blocks: [{presentation:{snapToGrid:false}}] } });
    for (const invalid of [{}, {linePitchTwips:0}, {linePitchTwips:31681}, {charSpace:-40961}, {charSpace:1.25}, {charSpace:393217}, {charSpace:1,other:0}]) {
      Object.assign(data.pageSetup, {grid: invalid});
      expect(() => parseSnapshot(snapshot)).toThrow("grid");
    }
  });

  it("validates character spacing, width and underline at the snapshot boundary", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document");
    const style = { ...plainInlineStyle(), underline: true, underlineStyle: "dashed" as const, letterSpacing: -0.5, charScale: 125, snapToGrid: false };
    const content = snapshot.artifact.payload.data.blocks[0].content!;
    content.runs = [{ start: 0, end: 5, style }];
    expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({ data: { blocks: [{ content: { runs: [{ style }] } }] } });
    for (const underlineStyle of ["thick", "dotDash", "dotDotDash", "doubleWavy"] as const) {
      const edge = { ...style, westernFontFamily: "Arial, sans-serif", underlineStyle, underlineColor: "#1267cd", strikethrough: true, doubleStrike: true, fontCaps: "smallCaps" as const, letterSpacing: -1000 / 15, charScale: 1 };
      content.runs[0].style = edge;
      expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({ data: { blocks: [{ content: { runs: [{ style: edge }] } }] } });
    }
    for (const [field, value] of [["snapToGrid", "false"], ["charScale", 0], ["charScale", 601], ["charScale", 85.5], ["letterSpacing", -129],
      ["letterSpacing", 129], ["letterSpacing", Infinity], ["letterSpacing", "1px"], ["underlineStyle", "blink"], ["doubleStrike", true], ["doubleStrike", 1], ["underlineColor", "url(x)"], ["westernFontFamily", 42], ["westernFontFamily", "  "], ["fontCaps", "title"]] as const) {
      content.runs[0].style = { ...style, [field]: value };
      expect(() => parseSnapshot(snapshot)).toThrow(field);
    }
    content.runs[0].style = style;
    for (const version of [12, 20, 26, 28, 29]) {
      snapshot.artifact.schemaVersion = version;
      expect(() => parseSnapshot(snapshot)).toThrow();
    }
  });

  it("requires a typed target for link blocks", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    snapshot.artifact.payload.data.blocks[0].kind = { type: "link" };
    expect(() => parseSnapshot(snapshot)).toThrow("link 必须包含 link data");
    snapshot.artifact.payload.data.blocks[0].data = { type: "link", data: { url: "https://openoffice.example" } };
    expect(parseSnapshot(snapshot).artifact.payload.kind).toBe("document");
  });

  it("preserves Unicode image alternative text and rejects oversized descriptions", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const image = snapshot.artifact.payload.data.blocks[0];
    image.kind = { type: "image" };
    image.content = null;
    image.data = {
      type: "image",
      data: {
        assetId: "asset-1",
        alt: "折线图 📈：九月营收上升",
        originalAssetId: null,
        transform: defaultImageTransform(),
        size: { width: null, height: null, lockAspectRatio: true },
        placement: { offsetX: 0, offsetY: 0 },
        caption: "",
      },
    };
    const parsed = parseSnapshot(snapshot);
    if (parsed.artifact.payload.kind !== "document") throw new Error("expected document payload");
    expect(parsed.artifact.payload.data.blocks[0].data).toMatchObject({ data: { alt: "折线图 📈：九月营收上升" } });
    const placement = image.data.data.placement;
    placement.wrapSide = "right";
    expect(parseSnapshot(snapshot).artifact.payload).toEqual(snapshot.artifact.payload);
    placement.offsetX = 20;
    expect(() => parseSnapshot(snapshot)).toThrow("右侧环绕");
    placement.wrapSide = "left";
    expect(parseSnapshot(snapshot).artifact.payload).toEqual(snapshot.artifact.payload);
    Object.assign(placement, {wrapSide: "unknown"});
    expect(() => parseSnapshot(snapshot)).toThrow("wrapSide");
    delete placement.wrapSide;
    (image.data as Extract<typeof image.data, { type: "image" }>).data.alt = "图".repeat(2_049);
    expect(() => parseSnapshot(snapshot)).toThrow("替代文本");
  });

  it("validates cell image anchors, dimensions and references before projection", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw Error();
    const block = snapshot.artifact.payload.data.blocks[0];
    block.kind = { type: "table" };
    block.content = null;
    const image: TableCellImage = { assetId: "asset", alt: "图一", width: 32, height: null };
    const cell = { id: "c", content: { text: "🙂\ufffc尾", runs: [] }, images: [image] };
    block.data = { type: "table", data: { columns: [{ id: "col", width: null }], mergedRanges: [],
      rows: [{ id: "r", height: null, cells: [cell] }] } };
    const parsed = parseSnapshot(snapshot).artifact.payload;
    if (parsed.kind !== "document" || parsed.data.blocks[0].data.type !== "table") throw Error();
    expect(parsed.data.blocks[0].data.data.rows[0].cells[0].images).toEqual([image]);
    for (const patch of [{assetId: ""}, {alt:"图".repeat(2049)}, {height:0}, {width:8193}, {source:"remote"}]) {
      cell.images = [{...image,...patch}];
      expect(() => parseSnapshot(snapshot)).toThrow();
    }
    cell.images = [image];
    cell.content.text = "缺锚点";
    expect(() => parseSnapshot(snapshot)).toThrow("锚点");
  });

  it("accepts structured table blocks and rejects malformed rows", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const table = snapshot.artifact.payload.data.blocks[0];
    table.kind = { type: "table" };
    table.content = null;
    table.data = {
      type: "table",
      data: {
        columns: [{ id: "c-1", width: null }, { id: "c-2", width: 120 }],
        rows: [{
          id: "r-1",
          height: null,
          cells: [
            {
              id: "cell-1",
              content: { text: "A", runs: [] },
              style: {
                borders: {
                  top: { style: "solid", color: "#1677ff", width: 1 },
                },
              },
            },
            { id: "cell-2", content: { text: "B", runs: [] } },
          ],
        }],
        mergedRanges: [],
      },
    };
    expect(parseSnapshot(snapshot).artifact.payload.kind).toBe("document");
    if (table.data.type !== "table") throw new Error("expected table data");
    table.data.data.rows[0].cells[0].style!.borders!.top!.color = "red";
    expect(() => parseSnapshot(snapshot)).toThrow("#RRGGBB");
    table.data.data.rows[0].cells[0].style!.borders!.top!.color = "#1677ff";
    table.data.data.rows[0].cells.pop();
    expect(() => parseSnapshot(snapshot)).toThrow("单元格数量");

    table.data.data.rows[0].cells.push({ id: "cell-2", content: { text: "B", runs: [] } });
    table.data.data.rows[0].height = 0;
    expect(() => parseSnapshot(snapshot)).toThrow("height");
    table.data.data.rows[0].height = null;
    table.data.data.rows[0].cells[0].style!.borders!.top!.width = 33;
    expect(() => parseSnapshot(snapshot)).toThrow("width");
  });

  it("keeps v3 merged ranges as stable row and column references", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const table = snapshot.artifact.payload.data.blocks[0];
    table.kind = { type: "table" };
    table.content = null;
    table.data = {
      type: "table",
      data: {
        columns: [{ id: "c-1", width: null }, { id: "c-2", width: null }],
        rows: [
          { id: "r-1", height: null, cells: [{ id: "cell-1", content: { text: "A", runs: [] } }, { id: "cell-2", content: { text: "B", runs: [] } }] },
          { id: "r-2", height: null, cells: [{ id: "cell-3", content: { text: "C", runs: [] } }, { id: "cell-4", content: { text: "D", runs: [] } }] },
        ],
        mergedRanges: [{ startRowId: "r-1", endRowId: "r-2", startColumnId: "c-1", endColumnId: "c-2" }],
      },
    };

    const parsed = parseSnapshot(snapshot);
    if (parsed.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const data = parsed.artifact.payload.data.blocks[0].data;
    expect(data).toEqual({
      type: "table",
      data: {
        columns: [{ id: "c-1", width: null }, { id: "c-2", width: null }],
        rows: [
          { id: "r-1", height: null, cells: [{ id: "cell-1", content: { text: "A", runs: [] }, style: {} }, { id: "cell-2", content: { text: "B", runs: [] }, style: {} }] },
          { id: "r-2", height: null, cells: [{ id: "cell-3", content: { text: "C", runs: [] }, style: {} }, { id: "cell-4", content: { text: "D", runs: [] }, style: {} }] },
        ],
        mergedRanges: [{ startRowId: "r-1", endRowId: "r-2", startColumnId: "c-1", endColumnId: "c-2" }],
      },
    });
  });

  it("requires the strict current schema version at the browser boundary", () => {
    for (const version of [3, 4]) {
      const snapshot = structuredClone(paragraphSnapshot());
      snapshot.artifact.schemaVersion = version;
      expect(() => parseSnapshot(snapshot)).toThrow(`不支持的 schema 版本：${version}`);
    }
  });

  it("round-trips the current block presentation/data boundary", () => {
    const snapshot = paragraphSnapshot();
    if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const block = snapshot.artifact.payload.data.blocks[0];
    block.presentation = {
      align: "center",
      list: { kind: "ordered", level: 2 },
      indentStart: 3,
      indentEnd: 1,
      firstLineIndent: 2,
      hangingIndent: 1,
      spacingBefore: 4,
      spacingAfter: 6,
      lineHeight: 1.5,
      namedStyle: { name: "Heading 2" },
      pageBreakBefore: false,
      keepLines: true,
      wordBreak: false,
    };
    block.data = { type: "todo", data: { checked: true } };
    block.kind = { type: "todo" };
    const parsed = parseSnapshot(structuredClone(snapshot));
    if (parsed.artifact.payload.kind !== "document") throw new Error("expected document payload");
    expect(parsed.artifact.schemaVersion).toBe(CURRENT_SCHEMA_VERSION);
    expect(parsed.artifact.payload.data.blocks[0]).toMatchObject({
      presentation: block.presentation,
      data: block.data,
    });
  });

  it("rejects retired DocumentBlock attrs and payload fields online", () => {
    for (const retiredField of ["attrs", "payload"] as const) {
      const snapshot = structuredClone(paragraphSnapshot());
      if (snapshot.artifact.payload.kind !== "document") throw new Error("expected document payload");
      Object.assign(snapshot.artifact.payload.data.blocks[0] as unknown as Record<string, unknown>, {
        [retiredField]: retiredField === "attrs" ? {} : null,
      });
      expect(() => parseSnapshot(snapshot)).toThrow("旧 attrs/payload");
    }
  });

  it("requires mergedRanges to be present and each range endpoint to be non-empty", () => {
    const missing = structuredClone(paragraphSnapshot());
    if (missing.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const missingTable = missing.artifact.payload.data.blocks[0];
    missingTable.kind = { type: "table" };
    missingTable.content = null;
    missingTable.data = {
      type: "table",
      data: {
        columns: [{ id: "c-1", width: null }],
        rows: [{ id: "r-1", height: null, cells: [{ id: "cell-1", content: { text: "", runs: [] } }] }],
      } as never,
    };
    expect(() => parseSnapshot(missing)).toThrow("mergedRanges");

    const invalid = structuredClone(paragraphSnapshot());
    if (invalid.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const invalidTable = invalid.artifact.payload.data.blocks[0];
    invalidTable.kind = { type: "table" };
    invalidTable.content = null;
    invalidTable.data = {
      type: "table",
      data: {
        columns: [{ id: "c-1", width: null }],
        rows: [{ id: "r-1", height: null, cells: [{ id: "cell-1", content: { text: "", runs: [] } }] }],
        mergedRanges: [{ startRowId: "", endRowId: "r-1", startColumnId: "c-1", endColumnId: "c-1" }],
      },
    };
    expect(() => parseSnapshot(invalid)).toThrow("table merge startRowId");
  });

  it("keeps table formatting commands typed at the protocol boundary", () => {
    const commands: DocumentCommand[] = [
      {
        type: "formatTableCells",
        blockId: "table-1",
        selection: { kind: "range", startRowId: "r-1", endRowId: "r-2", startColumnId: "c-1", endColumnId: "c-2" },
        patch: { fillColor: "#fff2cc", horizontalAlign: "center", verticalAlign: "middle" },
      },
      {
        type: "setTableBorders",
        blockId: "table-1",
        selection: { kind: "all" },
        patch: { top: { style: "solid", color: "#1677ff", width: 1 }, bottom: null },
      },
      {
        type: "applyTableBorderPreset",
        blockId: "table-1",
        selection: { kind: "all" },
        preset: "innerVertical",
        border: { style: "solid", color: "#1677ff", width: 1 },
      },
      { type: "setTableRowHeight", blockId: "table-1", rowId: "r-1", height: 48 },
      {
        type: "patchInlineRange",
        blockId: "paragraph-1",
        range: { start: 0, end: 4 },
        patch: { bold: true, fontSize: 18, color: "#3366ff", highlight: null },
      },
      {
        type: "patchTableCellInlineRange",
        blockId: "table-1",
        rowId: "r-1",
        cellId: "cell-1",
        range: { start: 0, end: 4 },
        patch: { bold: true, color: "#3366ff" },
      },
    ];
    expect(commands.map((command) => command.type)).toEqual([
      "formatTableCells",
      "setTableBorders",
      "applyTableBorderPreset",
      "setTableRowHeight",
      "patchInlineRange",
      "patchTableCellInlineRange",
    ]);
  });

  it("requires code blocks to carry an explicit config and fills config defaults", () => {
    const missingPayload = structuredClone(paragraphSnapshot());
    if (missingPayload.artifact.payload.kind !== "document") throw new Error("expected document payload");
    missingPayload.artifact.payload.data.blocks[0].kind = { type: "code" };
    expect(() => parseSnapshot(missingPayload)).toThrow("必须包含 code data");

    const partial = {
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact",
        schemaVersion: CURRENT_SCHEMA_VERSION,
        artifactId: "doc-code",
        revision: 0,
        kind: "document",
        payload: {
          kind: "document",
          data: {
            root: ["code-1"],
            blocks: [{
              id: "code-1",
              kind: { type: "code" },
              presentation: defaultBlockPresentation(),
              content: { text: "fn main() {}", runs: [] },
              children: [],
              data: { type: "code", data: { language: "rust" } },
            }],
            pageSetup: null,
            references: { bookmarks: [], captions: [], crossReferences: [] }, pageSemantics: { sections: [], footnotes: [], endnotes: [] },
          },
        },
      },
    };
    const parsed = parseSnapshot(partial);
    if (parsed.artifact.payload.kind !== "document") throw new Error("expected document payload");
    const data = parsed.artifact.payload.data.blocks[0].data;
    expect(data).toEqual({
      type: "code",
      data: {
        title: "",
        language: "rust",
        theme: "light",
        height: 200,
        showLineNumbers: true,
        wrap: false,
        indentMode: "spaces",
        indentWidth: 2,
        fontSize: 14,
      },
    });
  });

  it("strictly validates code payload combinations and settings", () => {
    const wrongPayload = structuredClone(paragraphSnapshot());
    if (wrongPayload.artifact.payload.kind !== "document") throw new Error("expected document payload");
    wrongPayload.artifact.payload.data.blocks[0].kind = { type: "code" };
    wrongPayload.artifact.payload.data.blocks[0].data = {
      type: "image",
      data: {
        assetId: "asset-1",
        alt: "",
        originalAssetId: null,
        transform: { crop: { top: 0, right: 0, bottom: 0, left: 0 }, flipHorizontal: false, flipVertical: false },
        size: { width: null, height: null, lockAspectRatio: true },
        placement: { offsetX: 0, offsetY: 0 },
        caption: "",
      },
    };
    expect(() => parseSnapshot(wrongPayload)).toThrow("code 必须包含 code data");

    const invalidConfig = (data: Record<string, unknown>) => ({
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact",
        schemaVersion: CURRENT_SCHEMA_VERSION,
        artifactId: "doc-code-invalid",
        revision: 0,
        kind: "document",
        payload: {
          kind: "document",
          data: {
            root: ["code-1"],
            blocks: [{
              id: "code-1",
              kind: { type: "code" },
              presentation: defaultBlockPresentation(),
              content: { text: "", runs: [] },
              children: [],
              data: { type: "code", data },
            }],
            pageSetup: null,
          },
        },
      },
    });
    expect(() => parseSnapshot(invalidConfig({ language: "java script" }))).toThrow("language");
    expect(() => parseSnapshot(invalidConfig({ indentMode: "spaces", indentWidth: 3 }))).toThrow("indentWidth");
    expect(() => parseSnapshot(invalidConfig({ showLineNumbers: "yes" }))).toThrow("showLineNumbers");
    expect(() => parseSnapshot(invalidConfig({ fontSize: 64 }))).toThrow("fontSize");
    expect(() => parseSnapshot(invalidConfig({ height: 120 }))).toThrow("height");
  });

  it("validates non-document artifact structure before the editor sees it", () => {
    const snapshot: SnapshotEnvelope = {
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact",
        schemaVersion: CURRENT_SCHEMA_VERSION,
        artifactId: "sheet-1",
        revision: 0,
        kind: "spreadsheet",
        payload: {
          kind: "spreadsheet",
          data: {
            metadata: { activeSheetId: null, calculationMode: "automatic", dateSystem: "excel1900", namedRanges: [] },
            sheets: [{
              id: "sheet-1",
              name: "Sheet 1",
              cells: [
                { row: 1, column: 1, attrs: {} },
                { row: 1, column: 1, attrs: {} },
              ],
              metadata: { visibility: "visible", rowCount: null, columnCount: null, freeze: { rows: 0, columns: 0 }, autoFilter: null, sort: null, conditionalFormats: [], dataValidations: [], mergedRanges: [], media: [] },
            }],
          },
        },
      },
    };
    expect(() => parseSnapshot(snapshot)).toThrow("重复 cell 坐标");
    const payload = snapshot.artifact.payload;
    if (payload.kind !== "spreadsheet") throw new Error("Expected spreadsheet");
    const sheet = payload.data.sheets[0]!;
    const a = { row: 0, column: 0, attrs: {} };
    const b = { row: 0, column: 1, attrs: {} };
    const c = { row: 1, column: 0, attrs: {} };
    for (const cells of [[a, b, c], [a, c, b]]) {
      const input = { ...snapshot, artifact: { ...snapshot.artifact, payload: {
        ...payload, data: { ...payload.data, sheets: [{ ...sheet, cells }] },
      } } };
      expect(() => parseSnapshot(input)).not.toThrow();
      cells.push(a);
      expect(() => parseSnapshot(input)).toThrow("重复 cell 坐标");
    }
  });

  it("parses typed named ranges and rejects duplicate or dangling references", () => {
    const snapshot: SnapshotEnvelope = {
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact",
        schemaVersion: CURRENT_SCHEMA_VERSION,
        artifactId: "named-ranges",
        revision: 0,
        kind: "spreadsheet",
        payload: {
          kind: "spreadsheet",
          data: {
            metadata: {
              activeSheetId: "data",
              calculationMode: "automatic",
              dateSystem: "excel1900",
              namedRanges: [{
                name: "Revenue",
                scopeSheetId: "summary",
                sheetId: "data",
                range: { startRow: 1, startColumn: 0, endRow: 4, endColumn: 0 },
              }],
            },
            sheets: ["data", "summary"].map((id) => ({
              id,
              name: id,
              cells: [],
              metadata: { visibility: "visible" as const, rowCount: null, columnCount: null, freeze: { rows: 0, columns: 0 }, autoFilter: null, sort: null, conditionalFormats: [], dataValidations: [], mergedRanges: [], media: [] },
            })),
          },
        },
      },
    };
    expect(parseSnapshot(snapshot).artifact.payload).toMatchObject({
      kind: "spreadsheet",
      data: { metadata: { namedRanges: [{ name: "Revenue", sheetId: "data" }] } },
    });

    const dangling = structuredClone(snapshot);
    if (dangling.artifact.payload.kind !== "spreadsheet") throw new Error("kind 应为 spreadsheet");
    dangling.artifact.payload.data.metadata.namedRanges[0].sheetId = "missing";
    expect(() => parseSnapshot(dangling)).toThrow("namedRanges");

    const duplicate = structuredClone(snapshot);
    if (duplicate.artifact.payload.kind !== "spreadsheet") throw new Error("kind 应为 spreadsheet");
    duplicate.artifact.payload.data.metadata.namedRanges.push({
      ...duplicate.artifact.payload.data.metadata.namedRanges[0],
      name: "revenue",
    });
    expect(() => parseSnapshot(duplicate)).toThrow("namedRanges");
  });

  it("accepts Rust Option::None serialized as explicit null in spreadsheet cells", () => {
    // 回归：Rust serde 把 Option::None 序列化为显式 null（不是缺省）。
    // TS 边界必须与 undefined 一并豁免，否则输入内容后刷新即抛
    // "formula 必须是字符串"。
    const snapshot: SnapshotEnvelope = {
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact",
        schemaVersion: CURRENT_SCHEMA_VERSION,
        artifactId: "sheet-1",
        revision: 1,
        kind: "spreadsheet",
        payload: {
          kind: "spreadsheet",
          data: {
            metadata: { activeSheetId: "s1", calculationMode: "automatic", dateSystem: "excel1900", namedRanges: [] },
            sheets: [{
              id: "s1",
              name: "Sheet 1",
              cells: [
                // 服务端实际持久化形态：显式 null 字段 + 一个带边框样式的格子。
                { row: 6, column: 4, value: "你好", formula: null, attrs: {}, style: null },
                {
                  row: 7, column: 4, value: null, formula: null, attrs: {},
                  style: { numberFormat: null, font: null, fill: null, alignment: null, borders: null },
                },
              ],
              metadata: { visibility: "visible", rowCount: null, columnCount: null, freeze: { rows: 0, columns: 0 }, autoFilter: null, sort: null, conditionalFormats: [], dataValidations: [], mergedRanges: [], media: [] },
            }],
          },
        },
      },
    };
    const parsed = parseSnapshot(snapshot);
    const payload = parsed.artifact.payload;
    if (payload.kind !== "spreadsheet") throw new Error("kind 应为 spreadsheet");
    expect(payload.data.sheets[0].cells[0]).toMatchObject({ row: 6, column: 4, value: "你好" });
    expect(payload.data.sheets[0].cells[0].formula).toBeUndefined();
    expect(payload.data.sheets[0].cells[1].value).toBeUndefined();
    expect(payload.data.sheets[0].cells[1].style).toEqual({
      numberFormat: null, font: null, fill: null, alignment: null, borders: null,
    });
  });

  it("validates the typed commit result boundary", () => {
    const result = parseCommitResult({
      protocolVersion: 1,
      artifactId: "doc-1",
      transactionId: "tx-1",
      revision: 4,
      invalidation: {
        changedEntities: [{ entityType: "document.block", entityId: "p-1" }],
        changedContainers: [],
        structureChanged: false,
      },
      mutations: [{ typeId: "document.mutation", payload: { type: "update" } }],
      events: [],
    });
    expect(result.invalidation.changedEntities[0].entityId).toBe("p-1");
    expect(() => parseCommitResult({ ...result, invalidation: null })).toThrow("invalidation");
  });

  it("rejects unsupported snapshot and commit protocol versions at the boundary", () => {
    const zero = structuredClone(paragraphSnapshot());
    zero.protocolVersion = 0;
    expect(() => parseSnapshot(zero)).toThrow("protocolVersion");

    const future = structuredClone(paragraphSnapshot());
    future.protocolVersion = 2;
    expect(() => parseSnapshot(future)).toThrow("protocol");

    expect(() => parseCommitResult({
      protocolVersion: 2,
      artifactId: "doc-1",
      transactionId: "tx-1",
      revision: 1,
      invalidation: { changedEntities: [], changedContainers: [], structureChanged: false },
      mutations: [],
      events: [],
    })).toThrow("protocol");
  });

  it("keeps opaque mutation and event payloads while validating stable identifiers", () => {
    const parsed = parseCommitResult({
      protocolVersion: 1,
      artifactId: "doc-1",
      transactionId: "tx-future",
      revision: 8,
      invalidation: {
        changedEntities: [{ entityType: "document.future", entityId: "opaque-1" }],
        changedContainers: [],
        structureChanged: false,
      },
      mutations: [{ typeId: "document.futureMutation", payload: { unknown: [1, true] } }],
      events: [{ eventId: "event-1", typeId: "document.futureEvent", payload: { opaque: true } }],
    });
    expect(parsed.mutations[0].payload).toEqual({ unknown: [1, true] });
    expect(parsed.events[0].typeId).toBe("document.futureEvent");

    expect(() => parseCommitResult({
      protocolVersion: 1,
      artifactId: "",
      transactionId: "tx-1",
      revision: 1,
      invalidation: { changedEntities: [], changedContainers: [], structureChanged: false },
      mutations: [],
      events: [],
    })).toThrow("artifactId");
  });

  it("parses typed mindmap settings and keeps viewport state out of the artifact", () => {
    const snapshot: SnapshotEnvelope = {
      protocolVersion: 1,
      artifact: {
        format: "open-office-artifact",
        schemaVersion: CURRENT_SCHEMA_VERSION,
        artifactId: "map-1",
        revision: 2,
        kind: "mindmap",
        payload: {
          kind: "mindmap",
          data: {
            settings: {
              layout: "mindMap",
              themeId: "ocean",
              connector: { shape: "curve", color: "#88aaff", width: 3, dashed: true },
            },
            root: "root",
            nodes: [{
              id: "root", parentId: null, content: null, collapsed: false, attrs: {},
              style: {
                shape: "pill", fillColor: "#fff", borderColor: null, textColor: null,
                borderWidth: 1, textAlign: "center", minWidth: 96, maxWidth: 320,
              },
              supplement: {
                note: { text: "detail", runs: [] }, hyperlink: "https://example.com",
                image: null, markers: ["important"],
              },
            }],
            edges: [],
            summaries: [],
            boundaries: [],
            formulas: [],
          },
        },
      },
    };
    const parsed = parseSnapshot(snapshot);
    if (parsed.artifact.payload.kind !== "mindmap") throw new Error("kind 应为 mindmap");
    expect(parsed.artifact.payload.data.settings.layout).toBe("mindMap");
    expect(parsed.artifact.payload.data.nodes[0].style.shape).toBe("pill");
    expect(parsed.artifact.payload.data.nodes[0].supplement.markers).toEqual(["important"]);
    expect(parsed.artifact.payload.data).not.toHaveProperty("viewport");

    const invalid = structuredClone(snapshot);
    const invalidData = invalid.artifact.payload.data as MindmapModel;
    invalidData.nodes[0]!.style.minWidth = 500;
    invalidData.nodes[0]!.style.maxWidth = 100;
    expect(() => parseSnapshot(invalid)).toThrow("宽度约束");

    const advanced = structuredClone(snapshot);
    const advancedData = advanced.artifact.payload.data as MindmapModel;
    advancedData.nodes.push(
      { ...structuredClone(advancedData.nodes[0]!), id: "a", parentId: "root", content: { text: "A", runs: [] } },
      { ...structuredClone(advancedData.nodes[0]!), id: "b", parentId: "root", content: { text: "B", runs: [] } },
    );
    advancedData.summaries.push({ id: "summary", startNodeId: "a", endNodeId: "b", content: { text: "结论", runs: [] } });
    advancedData.boundaries.push({ id: "boundary", rootNodeId: "a", label: null });
    advancedData.formulas.push({ id: "formula", nodeId: "b", source: "x^2", display: "block" });
    const parsedAdvanced = parseSnapshot(advanced);
    if (parsedAdvanced.artifact.payload.kind !== "mindmap") throw new Error("kind 应为 mindmap");
    expect(parsedAdvanced.artifact.payload.data.summaries[0]?.content.text).toBe("结论");
    const reversed = structuredClone(advanced);
    const reversedData = reversed.artifact.payload.data as MindmapModel;
    reversedData.summaries[0]!.startNodeId = "b";
    reversedData.summaries[0]!.endNodeId = "a";
    expect(() => parseSnapshot(reversed)).toThrow("正向");
    const duplicate = structuredClone(advanced);
    (duplicate.artifact.payload.data as MindmapModel).formulas[0]!.id = "a";
    expect(() => parseSnapshot(duplicate)).toThrow("全局唯一");
    const unknownAdvancedField = structuredClone(advanced);
    Object.assign((unknownAdvancedField.artifact.payload.data as MindmapModel).formulas[0]!, { expression: "legacy" });
    expect(() => parseSnapshot(unknownAdvancedField)).toThrow("不是受支持的字段");
  });
});

function plainInlineStyle() {
  return { bold: false, italic: false, underline: false, strikethrough: false, fontFamily: null, fontSize: null, color: null, highlight: null, verticalAlign: null };
}

function defaultBlockPresentation() {
  return {
    align: "left" as const,
    list: null,
    indentStart: 0,
    indentEnd: 0,
    spacingBefore: 0,
    spacingAfter: 0,
    lineHeight: 1,
    namedStyle: null,
  };
}


it("validates sparse widths and visibility at the snapshot boundary", () => {
  const entry = {column: 3, width: 144, hidden: true};
  const read = (...columnLayout: unknown[]) => parseSnapshot({protocolVersion:1, artifact:{
    format:"open-office-artifact",schemaVersion:CURRENT_SCHEMA_VERSION,artifactId:"sheet",revision:0,kind:"spreadsheet",
    payload:{kind:"spreadsheet",data:{metadata:{},sheets:[{id:"s",name:"Sheet",cells:[],metadata:{columnCount:5,columnLayout}}]}}
  }});
  expect(read(entry)).toMatchObject({artifact:{payload:{data:{sheets:[{metadata:{columnLayout:[entry]}}]}}}});
  expect(() => read(entry,entry)).toThrow("columnLayout");
  for (const patch of [{column:5},{column:-1},{width:0},{width:1786},{width:2.5},{hidden:"false"},{unknown:1}])
    expect(() => read({...entry,...patch})).toThrow("columnLayout");
});

it("validates sparse row layout at the snapshot boundary", () => {
  const snapshot = { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "sheet", revision: 0, kind: "spreadsheet", payload: { kind: "spreadsheet", data: { metadata: {}, sheets: [{ id: "s", name: "Sheet", cells: [], metadata: { rowLayout: [{ row: 2, height: 42, hidden: true }] } }] } } } };
  expect(() => parseSnapshot(snapshot)).not.toThrow();
  snapshot.artifact.payload.data.sheets[0].metadata.rowLayout[0].height = -1;
  expect(() => parseSnapshot(snapshot)).toThrow("rowLayout");
  snapshot.artifact.payload.data.sheets[0].metadata.rowLayout[0].height = 42;
  snapshot.artifact.payload.data.sheets[0].metadata.rowLayout.push({ row: 2, height: 21, hidden: false });
  expect(() => parseSnapshot(snapshot)).toThrow("rowLayout");
});

it("rejects unknown section starts and columns at the snapshot boundary", () => {
  const snapshot = paragraphSnapshot();
  const payload = snapshot.artifact.payload;
  if (payload.kind !== "document") throw new Error("expected document");
  const section = { id: "s1", startBlockId: "p-1", pageSetup: null, header: null,
    footer: null, pageNumbering: null, breakType: "oddPage" as const, columns: "three" as const };
  payload.data.pageSemantics.sections.push(section);
  expect(parseSnapshot(snapshot)).toEqual(snapshot);
  Object.assign(section, { breakType: "missing" });
  expect(() => parseSnapshot(snapshot)).toThrow();
  Object.assign(section, { breakType: "evenPage", columns: "invalid" });
  expect(() => parseSnapshot(snapshot)).toThrow();
});

it("parses expanded spreadsheet filters, validations, optionColors, and outline groups on v36", () => {
  const snapshot = {
    protocolVersion: 1,
    artifact: {
      format: "open-office-artifact",
      schemaVersion: CURRENT_SCHEMA_VERSION,
      artifactId: "sheet-data-parity",
      revision: 1,
      kind: "spreadsheet",
      payload: {
        kind: "spreadsheet",
        data: {
          metadata: { activeSheetId: "s1", calculationMode: "automatic", namedRanges: [] },
          sheets: [{
            id: "s1",
            name: "数据表",
            cells: [],
            metadata: {
              visibility: "visible",
              rowCount: 100,
              columnCount: 20,
              freeze: { rows: 1, columns: 0 },
              rowGroups: [
                { start: 1, end: 10 },
                { start: 2, end: 5, collapsed: true },
              ],
              columnGroups: [{ start: 1, end: 3, collapsed: true }],
              autoFilter: {
                range: { startRow: 0, startColumn: 0, endRow: 20, endColumn: 5 },
                columns: [
                  { column: 0, predicate: { type: "notContains", value: "草稿" } },
                  { column: 1, predicate: { type: "between", value: { min: 10, max: 50 } } },
                  { column: 2, predicate: { type: "isNotBlank" } },
                  { column: 3, predicate: { type: "fillColor", value: "#ffee00" } },
                  { column: 4, predicate: { type: "fontColor", value: null } },
                ],
              },
              sort: null,
              conditionalFormats: [],
              dataValidations: [
                {
                  id: "dv-range",
                  range: { startRow: 1, startColumn: 0, endRow: 20, endColumn: 0 },
                  kind: { type: "listRange", value: "=Sheet2!A1:A10" },
                  allowBlank: true,
                  multiple: true,
                  optionColors: { "高": "#ff4d4f", "中": "#faad14" },
                  errorMessage: null,
                },
                {
                  id: "dv-len",
                  range: { startRow: 1, startColumn: 1, endRow: 20, endColumn: 1 },
                  kind: { type: "textLength", value: { min: 2, max: 12, operator: "between" } },
                  allowBlank: true,
                  errorMessage: null,
                },
                {
                  id: "dv-op",
                  range: { startRow: 1, startColumn: 2, endRow: 20, endColumn: 2 },
                  kind: { type: "wholeNumber", value: { min: 1, max: 1, operator: "greaterThanOrEqual" } },
                  allowBlank: false,
                  errorMessage: "至少为 1",
                },
                {
                  id: "dv-unique",
                  range: { startRow: 1, startColumn: 3, endRow: 20, endColumn: 3 },
                  kind: { type: "unique" },
                  allowBlank: true,
                  errorMessage: "不允许重复",
                },
              ],
              mergedRanges: [],
              media: [],
            },
          }],
        },
      },
    },
  };
  const parsed = parseSnapshot(snapshot);
  expect(parsed.artifact.payload.kind).toBe("spreadsheet");
  if (parsed.artifact.payload.kind !== "spreadsheet") throw new Error("expected spreadsheet");
  const meta = parsed.artifact.payload.data.sheets[0]!.metadata;
  expect(meta.rowGroups).toEqual([{ start: 1, end: 10 }, { start: 2, end: 5, collapsed: true }]);
  expect(meta.columnGroups).toEqual([{ start: 1, end: 3, collapsed: true }]);
  expect(meta.dataValidations[0]!.optionColors).toEqual({ "高": "#ff4d4f", "中": "#faad14" });
  expect(meta.dataValidations[3]!.kind).toEqual({ type: "unique" });

  // Partial overlap in rowGroups is rejected.
  const overlapping = JSON.parse(JSON.stringify(snapshot));
  overlapping.artifact.payload.data.sheets[0].metadata.rowGroups = [
    { start: 1, end: 5 },
    { start: 3, end: 8 },
  ];
  expect(() => parseSnapshot(overlapping)).toThrow();
});
