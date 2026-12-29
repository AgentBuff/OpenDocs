// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ThemeRuntime } from "@open-office/ui";
import { createDocumentEngine, loadWasmDocumentEngine } from "@open-office/document-engine";
import { CURRENT_SCHEMA_VERSION, type DocumentCommand, type SnapshotEnvelope } from "@open-office/schema/artifact";
import { initSync } from "../../../packages/document-engine/wasm/oo_document_wasm.js";
import { api, ApiRequestError } from "../src/api.js";
import * as authFetchMod from "../src/auth/fetch.js";
import { BlockEditor } from "../src/blockEditor.js";
import { useBlockSession } from "../src/hooks/useBlockSession.js";
import { Editor } from "../src/Editor.js";
import { App } from "../src/App.js";
import { SharedDocument } from "../src/SharedDocument.js";
import { DocumentSharePanel, documentShareUrl } from "../src/chrome/DocumentSharePanel.js";
import { describeDocxLosses, documentPrintPageRules } from "../src/runtime/documentOutput.js";

initSync({module: readFileSync(resolve(dirname(fileURLToPath(import.meta.url)), "../../../packages/document-engine/wasm/oo_document_wasm_bg.wasm"))});
function snapshot(text: string, revision: number): SnapshotEnvelope {
  return { protocolVersion: 1, artifact: { format: "open-office-artifact", schemaVersion: CURRENT_SCHEMA_VERSION, artifactId: "doc", kind: "document", revision, payload: { kind: "document", data: {
    root: ["p"], blocks: [{ id: "p", kind: {type:"paragraph"}, data:{type:"none"}, children:[], content:{text,runs:[]}, presentation:{
      align:"left", list:null, indentStart:0, indentEnd:0, firstLineIndent:0, hangingIndent:0, spacingBefore:0, spacingAfter:0, lineHeight:1, namedStyle:null, pageBreakBefore:false, keepLines:false, wordBreak:false,
    }}], pageSetup:null, references:{bookmarks:[],captions:[],crossReferences:[]}, pageSemantics:{sections:[],footnotes:[],endnotes:[]},
  } } } };
}
let stream: EventSourceStub;
class EventSourceStub extends EventTarget implements authFetchMod.EventStreamHandle {
  close = vi.fn();
  constructor(readonly url: string) { super(); stream = this; }
  notify(revision: number) { this.dispatchEvent(new MessageEvent("revision", {data: JSON.stringify({kind:"revision", artifactId:"doc", revision, structureChanged:false, changedEntities:["p"]})})); }
}
let node: HTMLDivElement, root: Root;
function Editable() {
  const session = useBlockSession("doc");
  return <><span data-revision>{session.state.revision}</span>{session.state.error && <p>{session.state.error}</p>}<main className="editor__surface--blocks"><BlockEditor session={session}/></main></>;
}
beforeEach(() => {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  vi.spyOn(api, "documentProtection").mockResolvedValue({ version: 0, mode: "off" });
  vi.spyOn(authFetchMod, "openAuthenticatedEventStream").mockImplementation((url) => new EventSourceStub(url));
  for (const key of ["sessionStorage", "localStorage"]) {
    const values = new Map<string,string>();
    vi.stubGlobal(key, { getItem: (name: string) => values.get(name) ?? null, setItem: (name: string, value: string) => values.set(name, value),
      key: (index: number) => Array.from(values.keys())[index] ?? null, removeItem: (name: string) => values.delete(name), get length() { return values.size; } });
  }
  node = document.createElement("div"); document.body.append(node); root = createRoot(node);
});
afterEach(() => { act(() => root.unmount()); node.remove(); vi.restoreAllMocks(); vi.unstubAllGlobals(); });

describe("online document entry points", () => {
  it("surfaces an incompatible initial snapshot error cleanly in the editor", async () => {
    vi.stubGlobal("ResizeObserver", class { observe() {} unobserve() {} disconnect() {} });
    vi.spyOn(api, "getMeta").mockResolvedValue({ id: "doc", kind: "document", title: "联调", ownerId: "me",
      size: 0, version: 1, starred: false, createdAt: "2025-01-01", updatedAt: "2025-01-01" });
    vi.spyOn(api, "getArtifact").mockRejectedValue(new Error("不支持的 schema 版本：32"));
    await act(async () => root.render(<ThemeRuntime storageKey={null}>
      <Editor id="doc" title="联调" onBack={() => undefined} />
    </ThemeRuntime>));
    await vi.waitFor(() => expect(node.textContent).toContain("不支持的 schema 版本：32"));
  });
  it("uploads a file through the editor, commits it, reopens it and traverses attachment history", async () => {
    const engine = (await createDocumentEngine(loadWasmDocumentEngine)).loadSnapshot(snapshot("正文", 1));
    const meta = {id:"doc", kind:"document" as const, title:"文稿", ownerId:"me", size:0,
      version:1, starred:false, createdAt:"2025-01-01", updatedAt:"2025-01-01"};
    const history = () => ({ canUndo: engine.canUndo(), canRedo: engine.canRedo() });
    const ack = (transactionId: string) => ({
      artifactId: "doc", transactionId, protocolVersion: 1, revision: engine.revision(), ...history(),
      document: { ...meta, version: engine.revision() }, events: [], mutations: [], invalidation: { changedContainers: [], changedEntities: [], structureChanged: true },
    });
    vi.spyOn(api, "getMeta").mockResolvedValue(meta);
    vi.spyOn(api, "getArtifact").mockImplementation(async () => engine.readSnapshot());
    vi.spyOn(api, "getHistoryState").mockImplementation(async () => history());
    const submit = vi.spyOn(api, "submitTransaction").mockImplementation(async (_id, transaction) => {
      engine.dispatch({ baseRevision: transaction.baseRevision, commands: transaction.commands.map(c => c.payload as DocumentCommand) });
      return ack(transaction.transactionId);
    });
    vi.spyOn(api, "submitHistory").mockImplementation(async (_id, direction, revision, transactionId) => {
      expect(revision).toBe(engine.revision());
      if (direction === "undo") engine.undo(); else engine.redo();
      return ack(transactionId!);
    });
    const file = new File(["0123456789"], "交接表.csv", {type:"text/csv"});
    const upload = vi.spyOn(api, "uploadAsset").mockResolvedValue({
      artifactId:"doc", assetId:"asset-1", fileName:file.name, size:file.size, contentType:file.type,
      objectKey:"doc/assets/asset-1", refCount:0, checksum:"digest", createdAt:"2025-01-01", updatedAt:"2025-01-01",
    });
    const mount = () => act(async () => root.render(<ThemeRuntime storageKey={null}><Editor id="doc" title="文稿" onBack={() => undefined}/></ThemeRuntime>));
    const click = (name: string) => act(async () => {
      const button = node.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);
      expect(button?.disabled, name).toBe(false);
      button!.click();
    });
    const link = () => node.querySelector<HTMLAnchorElement>('a[download="交接表.csv"]');
    try {
      await mount();
      const picker = node.querySelector<HTMLInputElement>('input[aria-label="上传附件"]')!;
      await act(async () => {
        Object.defineProperty(picker, "files", {value: [file]});
        picker.dispatchEvent(new Event("change", { bubbles:true }));
      });
      expect(upload).toHaveBeenCalledWith("doc", file, file.name);
      expect(link()?.getAttribute("href")).toBe("/api/artifacts/doc/assets/asset-1");
      await click("保存");
      expect(submit.mock.calls[0]?.[1].commands[0]?.typeId).toBe("document.insertAttachment");
      await act(async () => root.render(null));
      await mount();
      expect(link()?.getAttribute("aria-label")).toBe("下载 交接表.csv");
      expect(node.querySelector(".block-attachment__size")?.textContent).toBe("10 B");
      await click("撤销");
      expect(link()).toBeNull();
      await click("重做");
      expect(link()?.getAttribute("href")).toBe("/api/artifacts/doc/assets/asset-1");
      expect(upload).toHaveBeenCalledTimes(1);
    } finally {
      await act(async () => root.render(null));
      engine.dispose();
    }
  });

  it.each(["readOnly", "controlsOnly"] as const)("blocks attachment uploads when protected in %s mode", async mode => {
    vi.mocked(api.documentProtection).mockResolvedValue({ version: 1, mode });
    vi.spyOn(api, "getArtifact").mockResolvedValue(snapshot("已保护", 1));
    vi.spyOn(api, "getHistoryState").mockResolvedValue({ canUndo: true, canRedo: false });
    vi.spyOn(api, "getMeta").mockResolvedValue({ id:"doc", kind:"document", title:"文稿", ownerId:"me", size:0,
      version:1, starred:false, createdAt:"2025-01-01", updatedAt:"2025-01-01" });
    const upload = vi.spyOn(api, "uploadAsset");
    await act(async () => root.render(<ThemeRuntime storageKey={null}><Editor id="doc" title="文稿" onBack={() => undefined}/></ThemeRuntime>));
    expect(node.querySelector(".block-row__content")?.getAttribute("contenteditable")).toBe("false");
    const picker = node.querySelector<HTMLInputElement>('input[aria-label="上传附件"]')!;
    await act(async () => {
      Object.defineProperty(picker, "files", { value: [new File(["test"], "test.csv")] });
      picker.dispatchEvent(new Event("change", { bubbles: true }));
    });
    expect(upload).not.toHaveBeenCalled();
  });

  it("releases a staged upload when its document closes before the upload finishes", async () => {
    vi.spyOn(api, "getArtifact").mockResolvedValue(snapshot("正在编辑", 1));
    vi.spyOn(api, "getHistoryState").mockResolvedValue({ canUndo:false, canRedo:false });
    vi.spyOn(api, "getMeta").mockResolvedValue({ id:"doc", kind:"document", title:"文稿", ownerId:"me", size:0,
      version:1, starred:false, createdAt:"2025-01-01", updatedAt:"2025-01-01" });
    const file = new File(["old"], "before-switch.txt");
    const asset = { artifactId:"doc", assetId:"staged", fileName:file.name, size:file.size, contentType:"text/plain",
      objectKey:"doc/assets/staged", refCount:0, checksum:"digest", createdAt:"2025-01-01", updatedAt:"2025-01-01" };
    let finishUpload!: (value: typeof asset) => void;
    const upload = vi.spyOn(api, "uploadAsset").mockImplementation(() => new Promise(resolve => { finishUpload = resolve; }));
    const discard = vi.spyOn(api, "deleteAsset").mockResolvedValue(undefined);
    const submit = vi.spyOn(api, "submitTransaction");
    await act(async () => root.render(<ThemeRuntime storageKey={null}><Editor id="doc" title="文稿" onBack={() => undefined}/></ThemeRuntime>));
    const picker = node.querySelector<HTMLInputElement>('input[aria-label="上传附件"]')!;
    await act(async () => {
      Object.defineProperty(picker, "files", { value:[file] });
      picker.dispatchEvent(new Event("change", { bubbles:true }));
    });
    expect(upload).toHaveBeenCalledOnce();
    await act(async () => root.render(null));
    await act(async () => finishUpload(asset));
    expect(discard).toHaveBeenCalledWith("doc", "staged");
    expect(submit).not.toHaveBeenCalled();
  });

  it("refreshes an open editor through its Rust WASM session and preserves an active IME composition", async () => {
    const get = vi.spyOn(api, "getArtifact").mockResolvedValue(snapshot("初稿", 1));
    vi.spyOn(api, "getHistoryState").mockResolvedValue({canUndo:false,canRedo:false});
    const submit = vi.spyOn(api, "submitTransaction");
    await act(async () => root.render(<Editable/>));
    await vi.waitFor(() => expect(node.querySelector('[contenteditable="true"]')?.textContent, node.textContent ?? "").toBe("初稿"));
    act(() => { node.querySelector<HTMLElement>('[contenteditable="true"]')!.focus(); document.dispatchEvent(new Event("compositionstart")); });
    get.mockResolvedValue(snapshot("远端更新", 2));
    await act(async () => stream.notify(2));
    expect(node.querySelector('[contenteditable="true"]')?.textContent).toBe("初稿");
    await act(async () => {
      document.dispatchEvent(new Event("compositionend"));
      await new Promise(resolve => setTimeout(resolve, 350));
    });
    expect(node.querySelector('[contenteditable="true"]')?.textContent).toBe("远端更新");
    expect(node.querySelector("[data-revision]")?.textContent).toBe("2");
    expect(submit).not.toHaveBeenCalled();
  });

  it("holds the remote snapshot while a local edit is waiting for a commit acknowledgement", async () => {
    const get = vi.spyOn(api, "getArtifact").mockResolvedValue(snapshot("共同底稿", 1));
    vi.spyOn(api, "getHistoryState").mockResolvedValue({canUndo:false,canRedo:false});
    vi.spyOn(api, "submitTransaction").mockImplementation(() => new Promise(() => {}));
    await act(async () => root.render(<Editable/>));
    const editable = node.querySelector<HTMLElement>('[contenteditable="true"]')!;
    await act(async () => {
      editable.focus();
      editable.textContent = "我的编辑";
      editable.dispatchEvent(new Event("input", { bubbles: true }));
    });
    get.mockResolvedValue(snapshot("另一个人的编辑", 2));
    await act(async () => {
      stream.notify(2); await new Promise(resolve => setTimeout(resolve, 300));
    });
    expect(editable.textContent).toBe("我的编辑");
    expect(get).toHaveBeenCalledTimes(1);
    expect(node.querySelector("[data-revision]")?.textContent).toBe("2");
  });

  it("renders a shared viewer without a writable editor, follows new revisions and removes the view after revocation", async () => {
    const access = vi.spyOn(api, "documentAccess").mockResolvedValue({artifactId:"doc", title:"共享文档", kind:"document", role:"viewer",
        security:{ version:0, allowCopy:true, allowComments:false, watermark:false, caption:"", opacity:16, angle:-24, fontSize:16, color:"gray" }});
    const get = vi.spyOn(api,"getArtifact").mockResolvedValue(snapshot("可读 <草稿>", 2));
    const submit = vi.spyOn(api,"submitTransaction");
    await act(async () => root.render(<SharedDocument id="doc" onBack={() => undefined}/>));
    expect(node.querySelector("article")?.textContent).toBe("可读 <草稿>");
    expect(node.querySelector("[contenteditable]")).toBeNull();
    get.mockResolvedValue(snapshot("新版本", 3));
    await act(async () => stream.notify(3));
    expect(node.querySelector("article")?.textContent).toBe("新版本");
    access.mockRejectedValue(new ApiRequestError(403,"未获授权"));
    await act(async () => { window.dispatchEvent(new Event("focus")); });
    expect(node.querySelector("article")).toBeNull();
    expect(node.textContent).toContain("未获授权");
    expect(submit).not.toHaveBeenCalled();
  });

  it("opens an existing document URL for a collaborator without exposing owner metadata", async () => {
    const path = location.href;
    window.history.replaceState(null, "", "?doc=doc");
    try {
      vi.spyOn(api, "getMeta").mockRejectedValue(new ApiRequestError(403,"权限不足"));
      vi.spyOn(api, "documentAccess").mockResolvedValue({artifactId:"doc", title:"文稿", kind:"document", role:"viewer",
        security:{ version:0, allowCopy:true, allowComments:false, watermark:false, caption:"", opacity:16, angle:-24, fontSize:16, color:"gray" }});
      vi.spyOn(api, "getArtifact").mockResolvedValue(snapshot("阅读内容", 1));
      await act(async () => root.render(<App/>));
      expect(node.querySelector("article")?.textContent).toBe("阅读内容");
      expect(node.querySelector("[contenteditable]")).toBeNull();
    } finally { window.history.replaceState(null, "", path); }
  });

  it("uses a clean share URL, refreshes membership after a confirmed removal and exposes permission errors", async () => {
    expect(documentShareUrl("a/b", "https://example.test/team?token=private#here")).toBe("https://example.test/team?doc=a%2Fb&shared=1");
    vi.spyOn(api,"documentCollaborators").mockResolvedValueOnce([{userId:"collaborator",role:"viewer"}]).mockResolvedValueOnce([]);
    const update = vi.spyOn(api,"setDocumentCollaborator").mockRejectedValueOnce(new ApiRequestError(403,"权限不足")).mockResolvedValueOnce(undefined);
    await act(async () => root.render(<DocumentSharePanel id="doc" role="owner" revision={1} onClose={() => undefined}/>));
    await act(async () => node.querySelector<HTMLButtonElement>('[aria-label="移除 collaborator"]')!.click());
    expect(node.textContent).toContain("权限不足");
    expect(node.textContent).toContain("collaborator");
    await act(async () => node.querySelector<HTMLButtonElement>('[aria-label="移除 collaborator"]')!.click());
    expect(update).toHaveBeenCalledWith("doc", "collaborator", null);
    expect(node.querySelector("li")).toBeNull();
  });

  it("preserves section paper sizes and reports DOCX export approximations", () => {
    const page = { width:720, height:540, marginTop:30, marginRight:24, marginBottom:40, marginLeft:27 };
    expect(documentPrintPageRules([{pageSetup:null},{pageSetup:page}])).toContain("@page ooSection1 {size:720pt 540pt;margin:30pt 24pt 40pt 27pt;}");
    expect(describeDocxLosses(null)).toBeNull();
    expect(describeDocxLosses("todoState:2,footnotes:1")).toContain("待办状态（2 处）、脚注（1 处）");
  });
});
