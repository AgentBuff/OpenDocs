# AgentBuff Office

AgentBuff Office is a multi-artifact online productivity platform for documents, spreadsheets,
presentations, mind maps, and whiteboards.

> **0.1.0-alpha.1 developer preview** · This AI-assisted project is intended for local evaluation with disposable copies of trusted files. Keep important data and production workloads separate. Read the [upgrade and rollback guide](RELEASE.md) before opening existing data.

Its core principle is that strict domain models, semantic transactions, and immutable snapshots
are the single source of truth. DOM, Canvas, SVG, and WebGL are renderers and interaction layers
only.

## License

This project is licensed under the [Apache License 2.0](LICENSE).

## Local development

Install stable Rust, wasm-pack, Node.js 22.22.2+ or 24.15+ on the respective LTS line, and pnpm 10.33.0. Start each terminal at the repository root.

```bash
rustup target add wasm32-unknown-unknown
OO_DATA_DIR=./.dev-data/core-local cargo run --locked -p oo-server
```

```bash
cd web
pnpm install --frozen-lockfile
pnpm dev
```

The Office workspace includes the [shared shell and design tokens](CONTRIBUTING.md#更新共享界面包) as source. A standalone build needs no sibling checkout or prebuilt UI packages.

Open <http://127.0.0.1:5174>. The web command builds WASM and proxies API requests to port 8787. Run AgentBuff Core at <http://127.0.0.1:18000> and sign in with a tenant account granted access to `office`. The [Core console](http://127.0.0.1:5170/) and [Studio](http://127.0.0.1:5175/) share the Core session. Studio uses a separate private service and data directory for embedded drafts. Keep both ports private. See [setup](RELEASE.md), [configuration](.env.example) and [security](SECURITY.md).

See [AGENTS.md](AGENTS.md) and [CONTRIBUTING.md](CONTRIBUTING.md) for architecture and
contribution conventions.

See [encrypted storage](crates/oo-server/ENCRYPTED-STORAGE.md) for an opt-in SQLCipher and encrypted blob deployment with a fresh data directory.

## Online documents

Owners can grant viewer or editor access by user ID from the Share panel, then copy the document link. The server checks the recipient's current identity when the link opens. Recipients must sign in to the corresponding tenant.

The review panel supports comments across paragraphs and visible table cells. For a suggestion across multiple targets, enter one replacement line per target. Accepting it preserves the paragraph and cell structure and commits one revision. Comments, replies and review decisions survive a disconnect and retry on reconnection.

Choose **Insert → Attachment** to put a file in the document as a separate block. Editors and viewers can download the original file after reopening the document. DOCX exports include the filename. The binary is available from the online document.

Open **Pagination preview** to see how the current text wraps on each section’s paper size. Use the arrow keys to inspect page breaks, headers and page numbers. Print from the preview to use those page breaks in the browser’s print or PDF dialog. DOCX downloads display format differences reported by the exporter.

## Whiteboard collaboration

Owners grant access by user ID in **Share**. Viewers can pan, zoom and read discussions. Editors can press `C`, click a point on the board and send a comment with `Ctrl + Enter` or `⌘ + Enter`. Search by author or message to locate, reply to, resolve or reopen a discussion. Comments stay at their board coordinates when objects move. Exports and undo history exclude discussions.

Press `N` to add a sticky note. If the editor knows the creator’s user ID, the note displays it. Select the note to hide or show the author in the property bar. Hiding the label leaves the author ID in the JSON export.

Open **More tools** (•••) on the left to add a web link, an online document or local files. Use `Ctrl + K` or `⌘ + K` to insert a link or edit the selected link. Linking a document leaves its access controls in place. The picker includes all five kinds of files you own, plus documents and whiteboards shared with you. Board viewers can download attachments. Each file must be nonempty and at most 32 MB. Dragging an image onto the board displays it inline. Use **Upload local files** to keep it as a downloadable attachment.

Choose **Mind map** on the whiteboard, then click to place a root. Double-click a topic to edit. Press `Tab` for a child, `Enter` for a sibling, or `Ctrl/⌘ + Enter` to save the label alone. Pressing `Enter` on a root creates another independent tree. The mind map template also supports branch editing.

Choose **Frame → Custom size** to place a frame by its center. Double-click its title to rename it. To download a PNG of the frame, use the property bar or right-click the frame and select **Generate frame image**. The export uses the synced version and ignores screen zoom.

Drag a frame title or use the arrow keys to move the frame and fully enclosed items. Partially enclosed items, other frames and review pins stay in place. A locked item inside the frame blocks a group move or cut. Copying a frame includes its contents. Deleting the frame alone preserves them.

Use the arrows in **Frame management** to change the presentation order. Start from the header or from a selected frame’s property bar. Viewers can also present. Navigate with arrow keys, Page Up / Page Down or a horizontal swipe. Esc restores your editing view.

Press `E` to erase ink. A click at an intersection removes the top stroke. During a drag, affected strokes fade until you release the pointer. Press Esc to cancel or undo the whole drag in one step.

The [Tencent Docs comparison](web/quality/tencent-docs-comparison.md) describes tested behavior and remaining gaps. The [toolbar inventory](web/quality/toolbar-inventory.md) lists observed controls by editor and region. Both reports are in Chinese.

中文版本：[README.zh-CN.md](README.zh-CN.md)
