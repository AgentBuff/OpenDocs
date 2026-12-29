// Detached anchors never reach a capture listener on document. All editor
// exports must use this function, including client-generated images and drafts.
export function startFileDownload(anchor: HTMLAnchorElement) {
  if (document.documentElement.dataset.enforcedWatermark === "true") {
    window.dispatchEvent(new Event("docs-watermark-required"));
    return;
  }
  anchor.click();
}
