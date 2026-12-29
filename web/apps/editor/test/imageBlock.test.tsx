import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";

import type { DocumentBlock } from "@open-office/schema/artifact";

import { fitCropToAspect, ImageCropOverlay, updateCrop } from "../src/blocks/image/ImageCropOverlay.js";
import { ImageBlockView } from "../src/blocks/renderers.js";
import type { BlockSessionApi } from "../src/hooks/useBlockSession.js";

const imageBlock: DocumentBlock = {
  id: "image-1",
  kind: { type: "image" },
  presentation: {
    align: "center",
    list: null,
    indentStart: 0,
      indentEnd: 0,
      firstLineIndent: 0,
      hangingIndent: 0,
      spacingBefore: 0,
      pageBreakBefore: false,
      keepLines: false,
      wordBreak: false,
    spacingAfter: 0,
    lineHeight: 1,
    namedStyle: null,
  },
  content: { text: "", runs: [] },
  children: [],
  data: {
    type: "image",
    data: {
      assetId: "asset-1",
      alt: "产品截图",
      originalAssetId: null,
      transform: { crop: { top: 0, right: 0, bottom: 0, left: 0 }, flipHorizontal: false, flipVertical: false },
      size: { width: null, height: null, lockAspectRatio: true },
      placement: { offsetX: 0, offsetY: 0 },
      caption: "",
    },
  },
};

const imageSession = {
  projection: { findLocation: () => ({ index: 0 }), getBlock: () => imageBlock },
  assetUrl: (assetId: string) => `/api/assets/${assetId}`,
  setBlockPresentation: () => undefined,
  deleteBlock: () => undefined,
  setActiveBlock: () => undefined,
  insertBefore: () => "before-image",
  insertAfter: () => "after-image",
  reportError: () => undefined,
} as unknown as BlockSessionApi;

describe("ImageBlockView", () => {
  it("renders object feedback and its own toolbar only while selected", () => {
    const selected = renderToStaticMarkup(<ImageBlockView block={imageBlock} session={imageSession} selected />);
    const idle = renderToStaticMarkup(<ImageBlockView block={imageBlock} session={imageSession} selected={false} />);

    expect(selected).toContain("block-image is-selected");
    expect(selected).toContain('aria-label="图片工具栏"');
    expect(selected).toContain('aria-label="图片环绕方式"');
    expect(selected).toContain('aria-label="图片文件操作"');
    expect(selected).toContain('aria-label="下载图片"');
    expect(selected).toContain('aria-label="裁剪图片"');
    expect(selected).toContain('aria-label="翻转图片"');
    expect(selected).toContain('aria-label="恢复原图"');
    expect(selected).toContain('aria-label="提取图片文字"');
    expect(selected.match(/<button[^>]*aria-label="提取图片文字"[^>]*>/)?.[0]).toContain('disabled=""');
    expect(selected).toContain('title="此浏览器无法启动本地文字识别"');
    expect(selected).toContain('aria-label="压缩图片"');
    expect(selected).toContain('aria-label="图片题注"');
    expect(selected).toContain('aria-label="删除图片"');
    expect(selected).toContain('aria-label="调整图片尺寸"');
    expect(selected).toContain('src="/api/assets/asset-1"');
    expect(idle).not.toContain('aria-label="图片工具栏"');
  });
});

describe("ImageCropOverlay & crop math", () => {
  const full = { top: 0, right: 0, bottom: 0, left: 0 };

  it("renders all 8 resize handles and toggles movable state cleanly", () => {
    const fullHtml = renderToStaticMarkup(<ImageCropOverlay crop={full} onChange={() => undefined} />);
    expect(fullHtml).toContain("block-image__crop-mask");
    expect(fullHtml).toContain("拖动四角或边缘调整裁剪范围");
    expect(fullHtml).not.toContain("block-image__crop-selection is-movable");
    for (const handle of ["n", "e", "s", "w", "nw", "ne", "se", "sw"]) {
      expect(fullHtml).toContain(`block-image__crop-handle--${handle}`);
    }

    const croppedHtml = renderToStaticMarkup(
      <ImageCropOverlay crop={{ top: 0.1, right: 0.1, bottom: 0.1, left: 0.1 }} onChange={() => undefined} />,
    );
    expect(croppedHtml).toContain("block-image__crop-selection is-movable");
    expect(croppedHtml).not.toContain("拖动四角或边缘调整裁剪范围");
  });

  it("resizes freely from all 8 handles and enforces minimum visible portion", () => {
    expect(updateCrop(full, "se", -0.25, -0.2)).toEqual({ top: 0, right: 0.25, bottom: 0.2, left: 0 });
    expect(updateCrop(full, "nw", 0.15, 0.1)).toEqual({ top: 0.1, right: 0, bottom: 0, left: 0.15 });
    expect(updateCrop(full, "ne", -0.2, 0.3)).toEqual({ top: 0.3, right: 0.2, bottom: 0, left: 0 });
    expect(updateCrop(full, "sw", 0.2, -0.3)).toEqual({ top: 0, right: 0, bottom: 0.3, left: 0.2 });
    expect(updateCrop(full, "n", 0, 0.25)).toEqual({ top: 0.25, right: 0, bottom: 0, left: 0 });
    expect(updateCrop(full, "s", 0, -0.25)).toEqual({ top: 0, right: 0, bottom: 0.25, left: 0 });
    expect(updateCrop(full, "w", 0.25, 0)).toEqual({ top: 0, right: 0, bottom: 0, left: 0.25 });
    expect(updateCrop(full, "e", -0.25, 0)).toEqual({ top: 0, right: 0.25, bottom: 0, left: 0 });

    const clamped = updateCrop(full, "se", -0.99, -0.99);
    expect(1 - clamped.left - clamped.right).toBeCloseTo(0.08, 6);
    expect(1 - clamped.top - clamped.bottom).toBeCloseTo(0.08, 6);
  });

  it("pans a cropped selection without distorting size and clamps to image bounds", () => {
    const start = { top: 0.2, right: 0.3, bottom: 0.2, left: 0.1 };
    const shifted = updateCrop(start, "move", 0.15, -0.1);
    expect(shifted.left).toBeCloseTo(0.25, 6);
    expect(shifted.right).toBeCloseTo(0.15, 6);
    expect(shifted.top).toBeCloseTo(0.1, 6);
    expect(shifted.bottom).toBeCloseTo(0.3, 6);

    const clamped = updateCrop(start, "move", 0.9, -0.9);
    expect(clamped.left).toBeCloseTo(0.4, 6);
    expect(clamped.right).toBeCloseTo(0, 6);
    expect(clamped.top).toBeCloseTo(0, 6);
    expect(clamped.bottom).toBeCloseTo(0.4, 6);
    expect(1 - clamped.left - clamped.right).toBeCloseTo(0.6, 6);
    expect(1 - clamped.top - clamped.bottom).toBeCloseTo(0.6, 6);
  });

  it("fits centered aspect ratios and preserves exact ratio while dragging corners and edges", () => {
    // 800x400 (2:1) landscape image fitted to 1:1 -> centered 400x400 square (left=0.25, right=0.25)
    const square = fitCropToAspect(800, 400, 1);
    expect(square.top).toBeCloseTo(0, 6);
    expect(square.bottom).toBeCloseTo(0, 6);
    expect(square.left).toBeCloseTo(0.25, 6);
    expect(square.right).toBeCloseTo(0.25, 6);

    // 400x800 (1:2) portrait image fitted to 16:9 -> full width, centered vertical band
    const wide = fitCropToAspect(400, 800, 16 / 9);
    expect(wide.left).toBe(0);
    expect(wide.right).toBe(0);
    const widePxW = (1 - wide.left - wide.right) * 400;
    const widePxH = (1 - wide.top - wide.bottom) * 800;
    expect(widePxW / widePxH).toBeCloseTo(16 / 9, 5);

    // Dragging SE corner under 1:1 lock keeps exact pixel square within bounds
    const cornerLocked = updateCrop(square, "se", -0.2, -0.05, {
      aspectRatio: 1,
      frameWidth: 800,
      frameHeight: 400,
    });
    const cornerPxW = (1 - cornerLocked.left - cornerLocked.right) * 800;
    const cornerPxH = (1 - cornerLocked.top - cornerLocked.bottom) * 400;
    expect(cornerPxW / cornerPxH).toBeCloseTo(1, 5);
    expect(cornerLocked.left).toBeCloseTo(square.left, 6);
    expect(cornerLocked.top).toBeCloseTo(square.top, 6);

    // Dragging N edge under 1:1 lock shrinks symmetrically in width and stays 1:1
    const edgeLocked = updateCrop(square, "n", 0, 0.25, {
      aspectRatio: 1,
      frameWidth: 800,
      frameHeight: 400,
    });
    const edgePxW = (1 - edgeLocked.left - edgeLocked.right) * 800;
    const edgePxH = (1 - edgeLocked.top - edgeLocked.bottom) * 400;
    expect(edgePxW / edgePxH).toBeCloseTo(1, 5);
    expect(edgeLocked.top).toBeCloseTo(0.25, 6);
    expect(edgeLocked.bottom).toBeCloseTo(0, 6);
  });
});
