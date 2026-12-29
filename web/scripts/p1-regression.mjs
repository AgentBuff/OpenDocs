// Keep the complete specs so adding cases or moving lines never drops coverage.
// The default Playwright config binds both servers to loopback and refuses
// port reuse. The identity fixture is local to this test process.
import { spawnSync } from "node:child_process";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";
import { existsSync } from "node:fs";

const specs = [
  "document/animated-png.spec.ts",
  "document/batch-images.spec.ts",
  "document/block-continuation.spec.ts",
  "document/body-mention.spec.ts",
  "document/mention-typing.spec.ts",
  "document/column-pagination.spec.ts",
  "document/context-actions.spec.ts",
  "document/office-clipboard.spec.ts",
  "document/nested-docx.spec.ts",
  "document/table-cell-pictures.spec.ts",
  "document/cross-paragraph-review.spec.ts",
  "document/document-grid.spec.ts",
  "document/document-protection.spec.ts",
  "document/document-selection.spec.ts",
  "document/export-integrity.spec.ts",
  "document/fonts.spec.ts",
  "document/full-adjust.spec.ts",
  "document/home-tools.spec.ts",
  "document/offline-collaboration.spec.ts",
  "document/outline-lists.spec.ts",
  "document/page-options.spec.ts",
  "document/page-semantics.spec.ts",
  "document/paged-editor.spec.ts",
  "document/paragraph-drag.spec.ts",
  "document/paragraph-spacing.spec.ts",
  "document/references.spec.ts",
  "document/review-presence.spec.ts",
  "document/review-projection.spec.ts",
  "document/ribbon-actions.spec.ts",
  "document/ruler.spec.ts",
  "document/section-bands.spec.ts",
  "document/session-recovery.spec.ts",
  "document/shape-gallery.spec.ts",
  "document/shape-group.spec.ts",
  "document/shape-connector.spec.ts",
  "document/floating-objects.spec.ts",
  "document/text-box.spec.ts",
  "document/toc.spec.ts",
  "document/typing-style.spec.ts",
  "document/watermark-collaboration.spec.ts",
  "document/word-art.spec.ts",
  "presentation/insert.spec.ts",
  "presentation/text-links.spec.ts",
  "spreadsheet/collection-routing.spec.ts",
  "spreadsheet/cut-reviews.spec.ts",
  "spreadsheet/range-window.spec.ts",
  "spreadsheet/smart-reference.spec.ts",
  "pdf-scan.spec.ts",
  "pdf-ruled.spec.ts",
  "pdf-replace.spec.ts",
  "pdf-replace-search.spec.ts",
  "pdf-replace-form.spec.ts",
  "pdf-replace-save.spec.ts",
  "spreadsheet/paste-fill.spec.ts",
  "spreadsheet/protection.spec.ts",
  "spreadsheet/range-formatting.spec.ts",
  "spreadsheet/reviews.spec.ts",
  "spreadsheet/row-context-menu.spec.ts",
  "spreadsheet/shift.spec.ts",
  "toolbar-workspace-collections.spec.ts",
  "folder-drop.spec.ts",
  "desktop-notice.spec.ts",
  "toolbar-workspace-folders.spec.ts",
  "toolbar-workspace-importrange.spec.ts",
  "toolbar-workspace-office.spec.ts",
  "toolbar-workspace-pdf.spec.ts",
  "toolbar-workspace-privacy.spec.ts",
  "toolbar-workspace-security.spec.ts",
  "toolbar-workspace-share.spec.ts",
  "toolbar-workspace-smart.spec.ts",
  "visual/chrome.spec.ts",
];
const cwd = fileURLToPath(new URL("../", import.meta.url));
for (const name of specs) {
  if (!existsSync(new URL("../apps/editor/e2e/" + name, import.meta.url))) throw new Error("P1 用例文件不存在 " + name);
}
const cli = createRequire(import.meta.url).resolve("@playwright/test/cli");
const result = spawnSync(process.execPath, [cli, "test", "--retries=0", ...specs, ...process.argv.slice(2)], {
  cwd,
  stdio: "inherit",
  env: { ...process.env, OO_TRUST_USER_HEADER: "1" },
});
if (result.error) throw result.error;
process.exitCode = result.status ?? 1;
