# OpenDocs

OpenDocs is a multi-artifact online productivity platform for documents, spreadsheets,
presentations, mind maps, and whiteboards.

> **Project status**: This is a pure AI Vibe Coding project. It is still at an early stage of
> development and is not ready for production or everyday use. Do not use it for important data,
> critical workflows, or any scenario that requires reliability guarantees.

Its core principle is that strict domain models, semantic transactions, and immutable snapshots
are the single source of truth. DOM, Canvas, SVG, and WebGL are renderers and interaction layers
only.

## License

This project is licensed under the [Apache License 2.0](LICENSE).

## Local development

```bash
cargo run -p oo-server
cd web && pnpm --filter @open-office/editor dev -- --host 127.0.0.1 --port 5174
```

- Frontend: `http://127.0.0.1:5174`
- Backend: `http://127.0.0.1:8787`

All configuration is read from the environment; every variable and its default is listed in
[`.env.example`](.env.example). To exercise collaboration roles (owner / editor / viewer),
presence and audit trails before real authentication exists, start the server with
`OO_TRUST_USER_HEADER=1` and send `X-OO-User: <id>`. That header is untrusted by default and a
request carrying it is rejected, so the switch has to be explicit.

See [AGENTS.md](AGENTS.md) and [CONTRIBUTING.md](CONTRIBUTING.md) for architecture and
contribution conventions.

## Online documents

Owners can grant viewer or editor access by user ID from the Share panel, then copy the document link. The server checks the recipient's current identity when the link opens. The local identity configuration above also applies to shared links.

The review panel supports comments across paragraphs and visible table cells. For a suggestion across multiple targets, enter one replacement line per target. Accepting it preserves the paragraph and cell structure and commits one revision. Comments, replies and review decisions survive a disconnect and retry on reconnection.

Choose **Insert → Attachment** to put a file in the document as a separate block. Editors and viewers can download the original file after reopening the document. DOCX exports include the filename. The binary is available from the online document.

Open **Pagination preview** to see how the current text wraps on each section’s paper size. Use the arrow keys to inspect page breaks, headers and page numbers. Print from the preview to use those page breaks in the browser’s print or PDF dialog. DOCX downloads display format differences reported by the exporter.

中文版本：[README.zh-CN.md](README.zh-CN.md)
