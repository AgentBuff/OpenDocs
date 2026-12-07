// @vitest-environment jsdom
import { Blob as HttpBlob, File as HttpFile } from "node:buffer";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { act } from "react";
import { createRoot } from "react-dom/client";
import { it, expect, vi } from "vitest";
import { parseSnapshot, type DocumentCommand } from "@open-office/schema/artifact";
import { ArtifactApiClient } from "@open-office/schema/api";
import { initSync } from "../../../packages/document-engine/wasm/oo_document_wasm.js";
import { openRouterTransport } from "./routerTransport.js";

it("uploads, persists, reopens, downloads, traverses history and previews two sections through the editor and Axum", async () => {
  const transport = await openRouterTransport();
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  // jsdom and Node have independent multipart implementations. Use the same File/Blob and
  // FormData constructors as Request so the actual fetch encoder writes the multipart body.
  const form = await new Response("", { headers: { "content-type": "application/x-www-form-urlencoded" } }).formData();
  vi.stubGlobal("Blob", HttpBlob);
  vi.stubGlobal("File", HttpFile);
  vi.stubGlobal("FormData", form.constructor);
  vi.stubGlobal("fetch", transport.fetchRequest);
  // Revision notifications are an open-ended stream. This single-client scenario awaits commits directly.
  vi.stubGlobal("EventSource", class extends EventTarget { close() {} });
  const node = document.body.appendChild(document.createElement("main"));
  const root = createRoot(node);
  const until = async (condition: () => boolean | Promise<boolean>, label: string) => {
    const deadline = Date.now() + 5000;
    do {
      let ready = false;
      await act(async () => {
        await new Promise(resolve => setTimeout(resolve, 30));
        ready = await condition();
      });
      if (ready) return;
    } while (Date.now() < deadline);
    throw new Error([label, node.querySelector(".alert")?.textContent].filter(Boolean).join(": "));
  };
  try {
    initSync({ module: readFileSync(resolve("packages/document-engine/wasm/oo_document_wasm_bg.wasm")) });
    // The editor's HTTP client captures fetch when imported.
    const { Editor } = await import("../src/Editor.js");
    const { ThemeRuntime } = await import("@open-office/ui");
    const client = new ArtifactApiClient();
    const created = await fetch("/api/artifacts", {
      method: "POST", headers: { "content-type": "application/json" },
      body: JSON.stringify({ kind: "document", title: "在线文档验收" }),
    });
    expect(created.status).toBe(201);
    const { id } = await created.json() as { id: string };
    const read = async () => {
      const response = await fetch(`/api/artifacts/${id}/snapshot`);
      expect(response.status).toBe(200);
      const { artifact } = parseSnapshot(await response.json());
      if (artifact.payload.kind !== "document") throw new Error("expected document");
      return { revision: artifact.revision, model: artifact.payload.data };
    };
    const hasAttachment = async () => (await read()).model.blocks.some(block => block.kind.type === "attachment");
    const mount = () => act(async () => root.render(<ThemeRuntime storageKey={null}>
      <Editor id={id} title="在线文档验收" onBack={() => undefined} />
    </ThemeRuntime>));
    const button = (name: string) => node.querySelector<HTMLButtonElement>(`button[aria-label="${name}"]`);
    const clickHistory = async (name: string) => {
      await until(() => button(name)?.disabled === false, name);
      await act(async () => button(name)!.click());
    };
    const filename = "归档.bin";
    const link = () => node.querySelector<HTMLAnchorElement>(`a[download="${filename}"]`);
    await mount();
    await until(() => !!node.querySelector('[contenteditable="true"]'), "editor loaded");
    const bytes = new Uint8Array([0, 127, 128, 255, 10]);
    const input = node.querySelector<HTMLInputElement>('input[aria-label="上传附件"]')!;
    Object.defineProperty(input, "files", { value: [new File([bytes], filename, { type: "application/octet-stream" })] });
    await act(async () => { input.dispatchEvent(new Event("change", { bubbles: true })); });
    await until(hasAttachment, "attachment committed");
    const savedRevision = (await read()).revision;
    await act(async () => root.render(null));
    await mount();
    await until(() => !!link(), "file reopened");
    const url = link()!.getAttribute("href")!;
    const file = await fetch(url);
    expect(file.status).toBe(200);
    expect(new Uint8Array(await file.arrayBuffer())).toEqual(bytes);
    expect(file.headers.get("content-disposition")).toContain(encodeURIComponent(filename));

    await clickHistory("撤销");
    await until(async () => !await hasAttachment(), "undo committed");
    await clickHistory("重做");
    await until(hasAttachment, "redo committed");
    await until(() => link()?.getAttribute("href") === url, "redo restored the same file");
    const { model, revision } = await read();
    expect(revision).toBe(savedRevision + 2);
    await act(async () => root.render(null));

    const commands: DocumentCommand[] = model.root.map((startBlockId, index) => ({
      type: "upsertSection", index, section: {
        id: `section-${index}`, startBlockId, pageSetup: null, header: null,
        footer: { default: { segments: [{ type: "pageNumber" }] }, firstPage: null, evenPages: null },
        pageNumbering: { startAt: index ? 9 : 1, format: "upperRoman" },
      },
    }));
    const transactionId = crypto.randomUUID();
    const result = await client.submitTransaction({
      protocolVersion: 1, artifactId: id, transactionId, intentId: transactionId, actorId: "docs-integration",
      origin: "local", baseRevision: revision,
      commands: commands.map(command => ({ commandId: crypto.randomUUID(), typeId: "document.upsertSection", payload: command })),
    });
    await mount();
    await until(() => !!link(), "section changes reopened");
    const previewButton = [...node.querySelectorAll("button")].find(item => item.textContent === "分页预览")!;
    await act(async () => previewButton.click());
    const dialog = node.querySelector("dialog")!;
    expect(dialog.querySelector('[role="status"]')?.textContent).toBe("第 1 / 2 页");
    const next = [...dialog.querySelectorAll("button")].find(item => item.textContent === "下一页")!;
    await act(async () => next.click());
    expect(dialog.querySelector('[role="status"]')?.textContent).toBe("第 2 / 2 页");
    expect(dialog.querySelector(".document-preview__paper")?.textContent).toContain(filename);
    expect(dialog.querySelector(".document-preview__band")?.textContent).toBe("IX");
    expect((await read()).revision).toBe(result.revision);
  } finally {
    await act(async () => root.unmount());
    await transport.close();
    vi.unstubAllGlobals();
    node.remove();
  }
}, 15_000);
