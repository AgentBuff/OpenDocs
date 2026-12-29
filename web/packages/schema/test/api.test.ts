import { describe, expect, it, vi } from "vitest";

import {
  ArtifactApiClient,
  parseApiError,
  parseArtifactSearchPage,
  parseWorkspaceDirectory, parseSpaceDirectory, parseInboxPage, parseSharingDirectory, parseOwnershipPreview, parseFileSecurity,
  parseArtifactAsset,
  parseArtifactTransactionHistoryState,
  parseArtifactTransactionResult,
  parseCapabilityCatalog,
  parseEventPage,
  parseDocumentPrintProjection,
  parseProjectionEnvelope,
  parseProjectionItem,
  parseProjectionItems,
  parsePresentationDeckProjection,
  parsePresentationNodeProjection,
  parsePresentationSlideProjection,
  parseMindmapProjection,
  parseDocumentPresencePage,
  parseDocumentReviewPage,
  parseDocumentSuggestion,
} from "../src/api.js";

const capabilities = {
  protocolVersion: 1,
  contractVersion: 2,
  transport: {
    snapshotEndpoint: "/api/artifacts/{artifactId}/snapshot",
    transactionEndpoint: "/api/artifacts/{artifactId}/transactions",
    revisionHeader: "If-Match",
    idempotencyHeader: "x-transaction-id",
  },
  artifacts: [{
    kind: "document",
    namespace: "document",
    features: {
      edit: "stable",
      history: "stable",
      projection: "stable",
      import: "stable",
      export: "preview",
      assets: "stable",
      presence: "preview",
    },
    commands: [],
  }],
};

describe("framework-free Artifact API boundary", () => {
  it("parses capability, projection and event contracts without UI dependencies", () => {
    expect(parseCapabilityCatalog(capabilities).artifacts[0]?.kind).toBe("document");
    expect(parseCapabilityCatalog(capabilities).artifacts[0]?.features.export).toBe("preview");
    expect(parseProjectionEnvelope({
      protocolVersion: 1,
      contractVersion: 1,
      artifactId: "a-1",
      revision: 4,
      projection: "block",
      data: { items: [] },
      truncated: false,
    }, "block").data).toEqual({ items: [] });
    expect(parseProjectionEnvelope({
      protocolVersion: 1,
      contractVersion: 1,
      artifactId: "a-1",
      revision: 4,
      projection: "tableOfContents",
      data: { items: [] },
      truncated: false,
    }, "tableOfContents").projection).toBe("tableOfContents");
    expect(parseDocumentPrintProjection({
      revision: 4,
      sections: [{ sectionId: "s-1", rootBlockIds: ["b-1"], pageSetup: null, header: null, footer: null, pageNumbering: null }],
      footnotes: [],
      endnotes: [],
      generatedReferences: [],
    }).sections[0]?.rootBlockIds).toEqual(["b-1"]);
    const print = { revision: 4, sections: [], footnotes: [], endnotes: [], generatedReferences: [{ referenceId: "caption", blockId: "caption-block", targetBlockId: "image", text: "图 1", placement: "before", valid: true }] };
    expect(parseDocumentPrintProjection(print).generatedReferences[0]?.text).toBe("图 1");
    expect(() => parseDocumentPrintProjection({ ...print, generatedReferences: [{ ...print.generatedReferences[0], valid: "true" }] })).toThrow();
    expect(() => parseDocumentPrintProjection({ ...print, generatedReferences: [{ ...print.generatedReferences[0], placement: "replace" }] })).toThrow();
    const entry = { blockId:"p", kind:"paragraph", parentId:null, order:0, children:[], outlineLevel:9 };
    expect(parseProjectionItem(entry)).toEqual(entry);
    for (const outlineLevel of [0,10,2.5,null]) expect(() => parseProjectionItem({...entry, outlineLevel})).toThrow("outlineLevel");
    expect(parseProjectionItems({ items: [{ blockId: "b-1", kind: "paragraph", parentId: null, order: 0, children: [] }] }).items[0]?.blockId).toBe("b-1");
    expect(parseProjectionItem({ blockId: "b-1", kind: "paragraph", parentId: null, order: 0, children: [], refs: [{
      artifactId: "a-1", blockId: "b-1", revision: 4, textRange: { start: 0, end: 3 }, headingPath: [],
    }] }).refs?.[0]?.textRange.end).toBe(3);
    expect(parseEventPage({ artifactId: "a-1", revision: 4, events: [] }).events).toEqual([]);
  });

  it("rejects malformed machine contracts", () => {
    expect(() => parseCapabilityCatalog({ ...capabilities, contractVersion: 0 })).toThrow("正整数");
    expect(() => parseCapabilityCatalog({ ...capabilities, artifacts: [{ ...capabilities.artifacts[0], features: { ...capabilities.artifacts[0].features, import: "maybe" } }] })).toThrow("features.import");
    expect(() => parseProjectionEnvelope({ projection: "unknown" })).toThrow("无效");
    expect(() => parseProjectionItems({ items: [{ blockId: "b-1", kind: "paragraph", parentId: null, order: -1, children: [] }] })).toThrow("非负整数");
    expect(() => parseProjectionItem({ blockId: "b-1", kind: "paragraph", parentId: null, order: 0, children: [], refs: [{
      artifactId: "a-1", blockId: "b-1", revision: 1, textRange: { start: 3, end: 1 }, headingPath: [],
    }] })).toThrow("不小于");
    expect(() => parseApiError({ error: "bad", code: "bad_request" })).toThrow("requestId");
    expect(() => parseApiError({ error: "bad", code: "bad_request", requestId: "err-1" })).toThrow("retryable");
  });

  it("accepts the server's empty 201 reply acknowledgement and transmits review state preconditions", async () => {
    const fetcher = vi.fn()
      .mockResolvedValueOnce(new Response(null, { status: 201 }))
      .mockResolvedValueOnce(new Response(null, { status: 204 }));
    const client = new ArtifactApiClient({ fetcher });
    await client.replyDocumentReview("doc", "thread", { messageId: "same", body: "回复", mentions: [] });
    await client.updateDocumentReview("doc", "thread", "resolved", 2);
    expect(fetcher.mock.calls[0][1].method).toBe("POST");
    expect(JSON.parse(fetcher.mock.calls[1][1].body)).toEqual({ state: "resolved", expectedStateVersion: 2 });
  });

  it("parses Document review and ephemeral selection references strictly", () => {
    expect(parseDocumentPresencePage({
      artifactId: "doc-1",
      ttlMs: 30_000,
      participants: [{
        sessionId: "browser-1", actorId: "user-1", displayName: "User", revision: 4,
        blockId: "b-1", selectedNodeIds: [],
        selection: { anchor: { blockId: "b-1", offset: 1 }, focus: { blockId: "b-1", offset: 3 } },
      }],
    }).participants[0]?.selection?.focus.offset).toBe(3);
    const reviews = parseDocumentReviewPage({
      artifactId: "doc-1",
      revision: 4,
      threads: [{
        threadId: "thread-1", artifactId: "doc-1", kind: "suggestion", state: "open",
        authorId: "user-1", anchorState: "stale", baseRevision: 3, stateVersion: 0,
        anchor: { version: 2, revision: 3, ranges: [{ blockId: "b-1", start: 1, end: 3 }] },
        quotedText: "中🙂",
        suggestion: { originalText: "中🙂", replacement: "text" },
        messages: [{ messageId: "m-1", authorId: "user-1", body: "change", mentions: ["reviewer"], createdAt: "2026-09-10T00:00:00Z" }],
        createdAt: "2026-09-10T00:00:00Z", updatedAt: "2026-09-10T00:00:00Z",
      }],
    });
    expect(reviews.threads[0]?.suggestion?.replacement).toBe("text");
    const parseFormat = (format: unknown, replacement = "中🙂") => parseDocumentReviewPage({
      ...reviews, threads: [{ ...reviews.threads[0], suggestion: { originalText: "中🙂", replacement, format } }],
    });
    const format = { attribute: "italic", enabled: true, original: "10" };
    expect(parseFormat(format).threads[0].suggestion?.format).toEqual(format);
    for (const invalid of [{ attribute: "link" }, { enabled: 1 }, { original: "1x" }, { original: "11" },
      { original: "000" }, { color: "red" }]) {
      expect(() => parseFormat({ ...format, ...invalid })).toThrow("格式修订");
    }
    expect(() => parseFormat(format, "替换")).toThrow("格式修订");
    const size = { attribute: "fontSize", value: 24, original: [{count: 1, value: 10.5}, {count: 1, value: null}] };
    expect(parseFormat(size).threads[0].suggestion?.format).toEqual(size);
    const reset = { attribute: "color", value: null, original: [{count: 2, value: "#123456"}] };
    expect(parseFormat(reset).threads[0].suggestion?.format).toEqual(reset);
    for (const [attribute, value] of [["underlineStyle", "dotDotDash"], ["letterSpacing", -1000 / 15]]) {
      const suggestion = { attribute, value, original: [{ count: 2, value: null }] };
      expect(parseFormat(suggestion).threads[0].suggestion?.format).toEqual(suggestion);
      expect(() => parseFormat({ ...suggestion, value: -129 })).toThrow();
    }
    for (const invalid of [
      { ...size, value: 0 }, { ...size, value: 513 }, { ...size, value: "24" }, { ...size, enabled: true },
      { ...size, original: [{count: 2, value: 24}] }, { ...size, original: [{count: 3, value: null}] },
      { ...size, original: [{count: 1, value: 12}, {count: 1, value: 12}] },
      { ...size, attribute: "fontSizeStep", value: 0 }, { ...size, attribute: "link" },
      { ...reset, value: "#11223" }, { ...reset, attribute: "underlineStyle", value: "dotted" },
      { ...reset, original: [{count: 2}] },
    ]) expect(() => parseFormat(invalid)).toThrow();
    expect(() => parseDocumentReviewPage({ ...reviews, threads: [{ ...reviews.threads[0], anchorState: "live" }] })).toThrow("anchorState");
  });

  it("parses the derived Mindmap layout without treating it as editable graph state", () => {
    const projection = parseMindmapProjection({
      theme: "light",
      layout: { width: 400, height: 136, nodes: [{ id: "root", depth: 0, x: 0, y: 0, width: 160, height: 40 }] },
      edges: { routes: [{ edgeId: null, parentId: "root", childId: "child", points: [{ x: 1, y: 2 }, { x: 3, y: 4 }] }] },
      advanced: {
        summaries: [{ summaryId: "summary-1", nodeIds: ["a", "b"], points: [{ x: 10, y: 20 }], labelAnchor: { x: 30, y: 40 } }],
        boundaries: [{ boundaryId: "boundary-1", nodeIds: ["a"], rect: { x: 1, y: 2, width: 100, height: 80 }, labelAnchor: { x: 4, y: 5 } }],
        formulas: [{ formulaId: "formula-1", nodeId: "a", anchor: { x: 6, y: 7 } }],
      },
    });
    expect(projection.layout.nodes[0]?.id).toBe("root");
    expect(projection.edges.routes[0]?.edgeId).toBeNull();
    expect(projection.advanced.summaries[0]?.nodeIds).toEqual(["a", "b"]);
    expect(projection.advanced.boundaries[0]?.rect.width).toBe(100);
    expect(projection.advanced.formulas[0]?.anchor).toEqual({ x: 6, y: 7 });
    expect(() => parseMindmapProjection({ ...projection, theme: "sepia" })).toThrow("theme");
  });

  it("uploads binary assets through the typed Artifact boundary", async () => {
    const requests: Array<{ url: string; init?: RequestInit }> = [];
    const client = new ArtifactApiClient({
      baseUrl: "http://api.test",
      fetcher: async (input, init) => {
        requests.push({ url: String(input), init });
        return new Response(JSON.stringify({
          artifactId: "a-1",
          assetId: "asset-1",
          objectKey: "a-1/assets/asset-1",
          contentType: "image/png",
          fileName: "shot.png",
          checksum: "abc123",
          size: 4,
          refCount: 0,
          createdAt: "2026-08-11T00:00:00Z",
          updatedAt: "2026-08-11T00:00:00Z",
        }), { status: 201, headers: { "content-type": "application/json" } });
      },
    });
    const asset = await client.uploadAsset("a-1", new Blob(["shot"], { type: "image/png" }), "shot.png");
    expect(asset.assetId).toBe("asset-1");
    expect(requests[0]?.url).toBe("http://api.test/api/artifacts/a-1/assets");
    expect(requests[0]?.init?.body).toBeInstanceOf(FormData);
    expect(client.assetUrl("a-1", "asset/1")).toBe("http://api.test/api/artifacts/a-1/assets/asset%2F1");
    expect(() => parseArtifactAsset({ ...asset, size: -1 })).toThrow("非负整数");
  });

  it("routes projections through one typed client and preserves structured errors", async () => {
    const calls: Array<{ url: string; init?: RequestInit }> = [];
    const client = new ArtifactApiClient({
      baseUrl: "http://api.test",
      fetcher: async (input, init) => {
        calls.push({ url: String(input), init });
        return new Response(JSON.stringify({
          protocolVersion: 1,
          contractVersion: 1,
          artifactId: "a-1",
          revision: 2,
          projection: "block",
          data: { items: [] },
          truncated: false,
        }), { status: 200, headers: { "content-type": "application/json" } });
      },
    });
    await client.blocks("a-1", { parentId: "root", limit: 20, include: ["headingPath"] });
    expect(calls[0]?.url).toContain("/api/artifacts/a-1/blocks?");
    expect(calls[0]?.url).toContain("parentId=root");
    expect(calls[0]?.init?.cache).toBe("no-store");

    const failing = new ArtifactApiClient({
      fetcher: async () => new Response(JSON.stringify({ error: "冲突", code: "version_conflict", requestId: "err-1", retryable: true }), { status: 409 }),
    });
    await expect(failing.capabilities()).rejects.toMatchObject({
      name: "ArtifactApiError",
      status: 409,
      envelope: { code: "version_conflict", requestId: "err-1", retryable: true },
    });
  });

  it("keeps history availability attached to accepted transaction responses", () => {
    const result = parseArtifactTransactionResult({
      protocolVersion: 1,
      artifactId: "a-1",
      transactionId: "tx-1",
      revision: 2,
      invalidation: { changedEntities: [], changedContainers: [], structureChanged: false },
      mutations: [],
      events: [],
      canUndo: true,
      canRedo: false,
    });
    expect(result).toMatchObject({ revision: 2, canUndo: true, canRedo: false });
    expect(() => parseArtifactTransactionResult({ ...result, canUndo: "yes" })).toThrow("布尔值");
  });

  it("reads canonical artifact history after a Presentation reload", async () => {
    const calls: string[] = [];
    const client = new ArtifactApiClient({
      baseUrl: "http://api.test",
      fetcher: async (input) => {
        calls.push(String(input));
        return new Response(JSON.stringify({ canUndo: true, canRedo: false }), {
          status: 200,
          headers: { "content-type": "application/json" },
        });
      },
    });
    await expect(client.history("presentation-1")).resolves.toEqual({ canUndo: true, canRedo: false });
    expect(calls).toEqual(["http://api.test/api/artifacts/presentation-1/history"]);
    expect(() => parseArtifactTransactionHistoryState({ canUndo: true, canRedo: "no" })).toThrow("布尔值");
  });

  it("validates slide-scoped Presentation nodes without accepting a second deck model", () => {
    const node = {
      id: "title-1",
      parentId: null,
      orderKey: "a",
      name: null,
      altText: null,
      layoutPlaceholderId: null,
      transform: { x: 0, y: 0, width: 100, height: 40, rotation: 0 },
      visible: true,
      locked: false,
      opacity: 1,
      kind: { type: "group", data: {} },
    };
    const slide = parsePresentationSlideProjection({
      slideId: "slide-1",
      orderKey: "a",
      name: "Intro",
      layoutId: null,
      background: { type: "solid", color: "#ffffff" },
      nodes: [node],
      assetIds: [],
    });
    expect(slide.nodes?.[0]?.id).toBe("title-1");
    expect(parsePresentationNodeProjection({
      slideId: "slide-1",
      node,
      childNodeIds: [],
      assetIds: [],
      slideNodeIds: ["title-1"],
    }).node.id).toBe("title-1");
    expect(() => parsePresentationNodeProjection({
      slideId: "slide-1",
      node,
      childNodeIds: ["missing"],
      assetIds: [],
      slideNodeIds: ["title-1"],
    })).toThrow("childNodeIds");
  });

  it("reads layout picker metadata without exposing a mutable master model", () => {
    expect(parsePresentationDeckProjection({
      pageSpec: { width: 12192000, height: 6858000, unit: "emu" },
      themeId: "theme-1", themeName: "Default", slideCount: 1, masterCount: 1, layoutCount: 1, assetCount: 0,
      masters: [{
        id: "master-1", name: "Default", placeholderCount: 2,
        master: { id: "master-1", name: "Default", background: { type: "none" }, placeholders: [] },
      }],
      layouts: [{
        id: "layout-title", masterId: "master-1", name: "Title", placeholderCount: 1,
        layout: { id: "layout-title", masterId: "master-1", name: "Title", placeholders: [] },
      }],
    })).toMatchObject({ layouts: [{ id: "layout-title", masterId: "master-1" }] });
    expect(() => parsePresentationDeckProjection({
      pageSpec: { width: 1, height: 1, unit: "emu" }, themeId: "theme-1", themeName: "Default", slideCount: 0,
      masterCount: 0, layoutCount: 1, assetCount: 0, masters: [], layouts: [{
        id: "layout-1", masterId: "missing", name: "Title", placeholderCount: 0,
        layout: { id: "layout-1", masterId: "missing", name: "Title", placeholders: [] },
      }],
    })).toThrow("引用不存在 master");
  });
});

it("retains structural suggestions and rejects incompatible ranges, formats and line breaks", () => {
  const anchor = { version: 2 as const, revision: 3, ranges: [
    { blockId: "a", start: 2, end: 4 }, { blockId: "b", start: 0, end: 1 },
  ] };
  const join = { originalText: "春🙂\n秋", replacement: "", structure: "joinParagraphs" };
  expect(parseDocumentSuggestion(join, anchor)).toEqual(join);
  expect(parseDocumentSuggestion(join)).toEqual(join);
  for (const extra of [{ structure: "join" }, { format: {} }, { replacement: "a\nb" }, { originalText: "春\n秋" }]) {
    expect(() => parseDocumentSuggestion({ ...join, ...extra }, anchor)).toThrow();
  }
  for (const extra of [{ blockId: "a" }, { rowId: "r", cellId: "c" }, { start: 1, end: 2 }]) {
    expect(() => parseDocumentSuggestion(join, { ...anchor, ranges: [anchor.ranges[0], { ...anchor.ranges[1], ...extra }] })).toThrow();
  }
});

describe("clear format review payload", () => {
  const anchor = { version: 2, revision: 3, ranges: [
    { blockId: "a", start: 2, end: 4 }, { blockId: "b", start: 0, end: 1 },
  ] } as const;
  const parse = (original: unknown[], extra = {}) => parseDocumentSuggestion({
    originalText: "春🙂\n秋", replacement: "春🙂\n秋", format: { attribute: "clearFormat", original, ...extra },
  }, { ...anchor, ranges: [...anchor.ranges] });
  const span = { count: 2, style: { charScale: 85, underline: true, underlineStyle: "double" } };
  it("counts scalars across paragraphs without separators", () => {
    expect(parse([span, { count: 1, style: {} }]).format).toMatchObject({ attribute: "clearFormat", original: [span, { count: 1 }] });
  });
  it("rejects unchanged, malformed, unmerged or link-bearing spans", () => {
    for (const value of [
      [], [span], [{ count: 3, style: {} }], [span, { ...span, count: 1 }],
      [span, { count: 1, style: { link: { type: "external", url: "https://example.com" } } }],
      [span, { count: 1, style: { bold: 1 } }], [span, { count: 1, style: { charScale: 0 } }],
      [{ count: 3, style: null }], [{ count: 3, style: { unknown: true } }], [{ count: 0, style: {} }, { ...span, count: 3 }],
    ]) expect(() => parse(value)).toThrow();
    expect(() => parse([{ ...span, count: 3 }], { value: null })).toThrow();
  });
});

describe("paragraph alignment review payload", () => {
  const left = { align: "left", wordBreak: false };
  const distributed = { align: "justify", wordBreak: true };
  const parse = (original: unknown[], value: unknown, target = {}) => parseDocumentSuggestion({
    originalText: "春🙂\n秋", replacement: "春🙂\n秋",
    format: { attribute: "paragraphAlignment", value, original },
  }, { version: 2, revision: 0, ranges: [
    { blockId: "a", start: 0, end: 2, ...target }, { blockId: "b", start: 0, end: 1 },
  ] });
  it("retains mixed originals and distinguishes justified from distributed text", () => {
    expect(parse([{ align: "justify", wordBreak: false }, distributed], distributed).format).toMatchObject({ value: distributed });
  });
  it("rejects incomplete, unchanged, unsupported, or table-scoped changes", () => {
    const both = [left, left];
    expect(() => parse([left], distributed)).toThrow();
    expect(() => parse(both, left)).toThrow();
    expect(() => parse(both, { align: "center", wordBreak: true })).toThrow();
    expect(() => parse(both, { ...distributed, spacingBefore: 4 })).toThrow();
    expect(() => parse(both, { align: "justify" })).toThrow();
    expect(() => parse(both, distributed, { rowId: "r", cellId: "c" })).toThrow();
  });
});

describe("工作台搜索网络边界", () => {
  const hit = { id: "a", title: "报告", ownerId: "u", role: "viewer", kind: "document",
    origin: "imported", updatedAt: "2026-01-02T12:00:00Z", snippet: "数据" };
  it("保留中文和特殊字符并要求禁用浏览器缓存", async () => {
    const fetcher = vi.fn(async (_input: RequestInfo | URL, _init?: RequestInit) =>
      Response.json({ matches: [hit], nextOffset: 21 }));
    const api = new ArtifactApiClient({ fetcher });
    const signal = new AbortController().signal;
    const query = { q: "数据 +&?", field: "body", templateId: "tpl-okr", access: "shared", offset: 20, limit: 1 } as const;
    await expect(api.searchArtifacts(query, signal)).resolves.toEqual({ matches: [hit], nextOffset: 21 });
    const [path, init] = fetcher.mock.calls[0]!;
    expect(Object.fromEntries(new URL(String(path), "https://example.org").searchParams)).toEqual({
      ...query, scope: "search", offset: "20", limit: "1",
    });
    expect(init).toMatchObject({ signal, cache: "no-store" });
  });
  it("拒绝无效权限、来源、时间、类型、摘要及重复或停滞的页面", () => {
    for (const patch of [{ role: "admin" }, { kind: "other" }, { origin: "remote" }, { id: "" },
      { updatedAt: "no" }, { ownerId: null }, { snippet: 1 }]) {
      expect(() => parseArtifactSearchPage({ matches: [{ ...hit, ...patch }], nextOffset: null })).toThrow();
    }
    expect(() => parseArtifactSearchPage({ matches: [hit, hit], nextOffset: null })).toThrow();
    expect(() => parseArtifactSearchPage({ matches: [hit], nextOffset: 20 }, 20)).toThrow();
    expect(() => parseArtifactSearchPage({ matches: [], nextOffset: 0 })).toThrow();
  });
});

describe("工作台目录网络边界", () => {
  const artifacts = [{ id:"doc", title:"计划", kind:"document", ownerId:"me", size:1, version:1,
    starred:false, createdAt:"2026-01-02T00:00:00Z", updatedAt:"2026-01-02T00:00:00Z" }];
  const folder = { id: "a", name: "项目", parentId: null, version: 1 };
  const child = { ...folder, id: "b", parentId: "a" };
  const placement = { artifactId: "doc", folderId: "b" };
  it("不依赖父节点顺序，保留文件位置", () => {
    const data = { artifacts, folders: [child, folder], placements: [placement] };
    expect(parseWorkspaceDirectory(data)).toEqual(data);
  });
  it("拒绝环、悬空引用、重复位置、空名称和无效版本", () => {
    for (const folders of [[child], [folder, folder], [{ ...folder, parentId: "b" }, child],
      [{ ...folder, name: " " }], [{ ...folder, version: 0 }], [{ ...folder, id: "root" }]]) {
      expect(() => parseWorkspaceDirectory({ artifacts, folders, placements: [] })).toThrow();
    }
    expect(() => parseWorkspaceDirectory({ artifacts: [], folders: [folder, child], placements: [placement] })).toThrow();
    expect(() => parseWorkspaceDirectory({ artifacts: [...artifacts,...artifacts], folders: [], placements: [] })).toThrow();
    expect(() => parseWorkspaceDirectory({ artifacts, folders: [folder], placements: [placement] })).toThrow();
    expect(() => parseWorkspaceDirectory({ artifacts, folders: [folder, child], placements: [placement, placement] })).toThrow();
  });
});

it("共享空间按空间隔离文件和目录，校验继承权限、所有权与成员可见性", () => {
  const space = { id: "a", ownerId: "me", role: "owner", name: "组", watermark: true, version: 1 };
  const other = { ...space, id: "b", ownerId: "user", role: "editor" };
  const member = { spaceId: "a", userId: "user", role: "viewer" };
  const parent = { spaceId: "a", id: "1", name: "资料", parentId: null, readOnly: true, locked: true };
  const child = { ...parent, id: "2", parentId: "1", readOnly: false };
  const file = { spaceId: "a", folderId: "2", id: "f", kind: "mindmap", title: "图", ownerId: "me", role: "owner", updatedAt: "2026-12-01" };
  const data = { userId: "me", spaces: [space, other], members: [member], folders: [child, parent],
    files: [file, { ...file, spaceId: "b", folderId: null }] };
  expect(parseSpaceDirectory(data)).toEqual(data);
  for (const invalid of [{ spaces: [space, space] }, { spaces: [{ ...space, role: "viewer" }, other] },
    { members: [member, member] }, { members: [{ ...member, spaceId: "b" }] }, { members: [{ ...member, role: "owner" }] },
    { folders: [child, { ...parent, parentId: "2" }] }, { folders: [parent, { ...child, locked: false }] },
    { folders: [child, { ...parent, spaceId: "b" }] }, { files: [file, file] }, { files: [{ ...file, role: "editor" }] },
    { files: [{ ...file, spaceId: "b" }] }, { files: [{ ...file, kind: "other" }] }])
    expect(() => parseSpaceDirectory({ ...data, ...invalid })).toThrow();
});

it("协作通知拒绝无效来源、越界游标、重复消息和伪造角色", () => {
  const share = { id: 4, artifactId: "file", title: "周报", kind: "document", role: "viewer", actor: "alice",
    event: "share", preview: null, threadId: null, createdAt: "2026-12-26T09:00:00Z", seen: false };
  const smart = {...share, kind:"spreadsheet",smartSheet:"sheet-2",preview:"工时 · 2 条记录"};
  for (const event of ["smartCreated","smartUpdated","smartDue"]) {
    const item={...smart,event};
    expect(parseInboxPage({items:[item],nextBefore:null}).items).toEqual([item]);
    for (const update of [{smartSheet:""},{threadId:"t"},{preview:null},{kind:"document"},{formId:"form"},{event:"share",preview:null}])
      expect(()=>parseInboxPage({items:[{...item,...update}],nextBefore:null})).toThrow();
  }
  const reply = { ...share, id: 3, event: "reply", threadId: "t", preview: "答复" };
  const sample = {items: [share, reply], nextBefore: 3};
  expect(parseInboxPage(sample)).toEqual(sample);
  const reminder = {id:5,kind:"spreadsheet",title:"报名",role:"respondent",actor:"alice",formId:"form",
    event:"collectionReminder",threadId:null,preview:null,createdAt:share.createdAt,seen:false};
  const answer = {...share,kind:"spreadsheet",role:"owner",event:"collectionAnswer"};
  const modified = {...answer,id:3,event:"collectionEdit"};
  const items=[reminder,answer,modified];
  expect(parseInboxPage({items,nextBefore:null}).items).toEqual(items);
  for (const row of [{...reminder,artifactId:"file"},{...reminder,role:"owner"},{...reminder,preview:"secret"},
      {...answer,role:"viewer"},{...modified,formId:"form"},{...modified,kind:"document"}])
    expect(() => parseInboxPage({items:[row],nextBefore:null})).toThrow();
  const ownership = { ...share, event:"ownership", role:"owner" };
  expect(parseInboxPage({items:[ownership],nextBefore:null}).items[0]).toEqual(ownership);
  for (const row of [{...share,event:"ownership"}, {...share, event:"unknown"}, {...share, role:"admin"}, {...share, preview:"意外内容"},
    {...reply, threadId:null}, {...reply, createdAt:"bad"}, {...share, seen:1}])
    expect(() => parseInboxPage({ items:[row], nextBefore:null })).toThrow();
  for (const input of [{...sample,nextBefore:4}, {...sample,items:[reply,share]}, {...sample,items:[reply,reply]}])
    expect(() => parseInboxPage(input)).toThrow();
});

it("组织目录要求有效的作用域、唯一用户和明确的成员归属", () => {
  const org = { id:"a", name:"团队", role:null };
  const dept = { id:"ds", name:"设计", role:"viewer" };
  const member = { userId:"bob", displayName:"张同学", departmentId:"ds" };
  const valid = { organization:org, departments:[dept], members:[member] };
  expect(parseSharingDirectory(valid)).toEqual(valid);
  const recent = { organization:null, departments:[], members:[{...member, departmentId:null}] };
  expect(parseSharingDirectory(recent)).toEqual(recent);
  for (const change of [
    { organization:null }, { organization:{...org,role:"owner"} }, { departments:[dept,dept] },
    { departments:[{...dept,id:" "}] }, { members:[member,member] }, { members:[{...member,userId:""}] },
    { members:[{...member,departmentId:"other"}] }, { members:recent.members },
  ]) expect(() => parseSharingDirectory({...valid,...change})).toThrow();
});

it("转交预览绑定文件和接收人，要求合法角色、版本与空间影响", () => {
  const space = { id:"one", name:"工作区", retained:false };
  const data = { artifactId:"a", ownerId:"owner", userId:"target", title:"设计", revision:2, generation:0,
    grantCreatedAt:"2026-12-26T10:00:00Z", role:"editor", spaces:[space], documentProtected:false, spreadsheetProtected:true };
  expect(parseOwnershipPreview(data,"a","target")).toEqual(data);
  for (const change of [{ artifactId:"b" }, { userId:"owner" }, { ownerId:"target" }, { role:"owner" },
    { revision:0 }, { generation:-1 }, { grantCreatedAt:"" }, { spaces:[space,space] },
    { spaces:[{...space, retained:"no"}] }, { documentProtected:null }])
    expect(() => parseOwnershipPreview({...data,...change},"a","target")).toThrow();
});

it("checks file access flags, watermark text and style limits", () => {
  const policy = { version: 0, allowCopy: true, allowComments: false, watermark: true,
    caption: "", fontSize: 16, opacity: 16, color: "gray", angle: -24 };
  expect(parseFileSecurity(policy)).toEqual(policy);
  for (const invalid of [{ version: -1 }, { allowCopy: "false" }, { allowComments: null }, { watermark: 1 },
    { caption: "x\u202ey" }, { caption: "字".repeat(33) }, { opacity: 36 }, { opacity: 7 }, { angle: -30 },
    { fontSize: 27 }, { color: "yellow" }]) expect(() => parseFileSecurity({ ...policy, ...invalid })).toThrow();
});

it("列表层级修订必须绑定列表快照和单步缩进量", () => {
  const parse = (listStep: unknown, level: number, next: number, indentStart = 1) =>
    parseDocumentSuggestion({
      originalText:"文",replacement:"文",format:{
        attribute:"paragraphLayout",field:"indentStart",listStep,
        original:[{lineHeight:1,indentStart,spacingBefore:0,spacingAfter:0,list:{kind:"ordered",level}}],
        value:[next],
      },
    });
  expect(parse(1,0,2).format).toMatchObject({listStep:1,value:[2]});
  expect(parse(-1,12,0).format).toMatchObject({listStep:-1,value:[0]});
  expect(parse(1,1,20,20).format).toMatchObject({listStep:1,value:[20]});
  expect(() => parse(1,9,1)).toThrow();
  expect(() => parse(-1,0,1)).toThrow();
  expect(() => parse(2,1,3)).toThrow();
  expect(() => parse(1,2,3)).toThrow();
  expect(() => parse(undefined,2,2)).toThrow();
});
