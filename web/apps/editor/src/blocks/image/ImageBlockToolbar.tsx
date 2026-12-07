import { canRecognizeImageLocally, recognizeImageText } from "../../ocr/localImageOcr.js";
import { useCallback, useEffect, useRef, useState } from "react";

import { Icon, Toolbar, ToolbarButton, ToolbarGroup, ToolbarSeparator } from "@open-office/ui";
import { defaultImageTransform, type ImageBlock, type ImageTransform, type RichText } from "@open-office/schema/artifact";

import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import { useManagedOverlay } from "../../interaction/OverlayCoordinator.js";

type ImagePanel = "crop" | "flip" | "caption" | "alt" | null;

function cropIsDefault(transform: ImageTransform): boolean {
  const { crop } = transform;
  return crop.top === 0 && crop.right === 0 && crop.bottom === 0 && crop.left === 0;
}

function transformIsDefault(transform: ImageTransform): boolean {
  return cropIsDefault(transform) && !transform.flipHorizontal && !transform.flipVertical;
}

async function compressAsset(assetUrl: string): Promise<File> {
  const response = await fetch(assetUrl);
  if (!response.ok) throw new Error("无法读取图片资源");
  const source = await response.blob();
  const bitmap = await createImageBitmap(source);
  const scale = Math.min(1, 2560 / Math.max(bitmap.width, bitmap.height));
  const width = Math.max(1, Math.round(bitmap.width * scale));
  const height = Math.max(1, Math.round(bitmap.height * scale));
  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d");
  if (!context) throw new Error("浏览器不支持图片压缩");
  context.drawImage(bitmap, 0, 0, width, height);
  bitmap.close();
  const compressed = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/webp", 0.78));
  if (!compressed) throw new Error("图片压缩失败");
  if (compressed.size >= source.size) throw new Error("压缩后文件未变小，已保留原图");
  return new File([compressed], "compressed-image.webp", { type: "image/webp" });
}

/**
 * Object-local image commands. The toolbar deliberately maps one-to-one to
 * persisted ImageBlock operations; text alignment and generic link copying
 * stay outside this object surface.
 */
export function ImageBlockToolbar({
  blockId,
  image,
  assetUrl,
  session,
  cropDraft,
  onCropDraftChange,
  onCropEditingChange,
  onCropCommit,
}: {
  blockId: string;
  image: ImageBlock;
  assetUrl: string;
  session: BlockSessionApi;
  cropDraft: ImageTransform | null;
  onCropDraftChange: (next: ImageTransform | null) => void;
  onCropEditingChange: (editing: boolean) => void;
  onCropCommit: (transform: ImageTransform) => void;
}) {
  const rootRef = useRef<HTMLDivElement>(null);
  const suppressTextBlurCommitRef = useRef(false);
  const [panel, setPanel] = useState<ImagePanel>(null);
  const [busy, setBusy] = useState(false);
  const [transformDraft, setTransformDraft] = useState<ImageTransform | null>(null);
  const [captionDraft, setCaptionDraft] = useState(image.caption);
  const [altDraft, setAltDraft] = useState(image.alt);
  const canExtractText = canRecognizeImageLocally();
  const ocrAbort = useRef<AbortController | null>(null);
  const [ocrProgress, setOcrProgress] = useState<string | null>(null);
  useEffect(() => () => { ocrAbort.current?.abort(); }, []);

  const transform = panel === "crop" ? cropDraft ?? image.transform : transformDraft ?? image.transform;
  const commitTransform = () => {
    const draft = panel === "crop" ? cropDraft : transformDraft;
    if (!draft) return;
    setTransformDraft(null);
    onCropDraftChange(null);
    if (panel === "crop") onCropCommit(draft);
    else session.setImageConfig(blockId, { transform: draft });
  };
  const commitCaption = () => {
    const next = captionDraft.trim();
    if (next !== image.caption) session.setImageConfig(blockId, { caption: next });
  };
  const commitAlt = () => {
    const next = altDraft.trim();
    if (next !== image.alt) session.setImageConfig(blockId, { alt: next });
  };
  const restoreImageFocus = useCallback(() => {
    // Moving focus out of the input fires blur before React removes it. A
    // keyboard cancel must not commit the draft through that blur handler.
    suppressTextBlurCommitRef.current = true;
    rootRef.current?.closest<HTMLElement>(".block-image")?.focus({ preventScroll: true });
  }, []);
  const reset = () => {
    session.setImageConfig(blockId, {
      assetId: image.originalAssetId ?? image.assetId,
      originalAssetId: null,
      transform: defaultImageTransform(),
    });
    setPanel(null);
  };

  const downloadAsset = () => {
    const anchor = document.createElement("a");
    anchor.href = assetUrl;
    anchor.download = "image";
    anchor.rel = "noopener";
    anchor.click();
    anchor.remove();
  };

  const extractText = async () => {
    if (ocrAbort.current) return;
    if (!canExtractText) { session.reportError("当前浏览器无法启动本地文字识别"); return; }
    const source = session.projection.getBlock(blockId);
    const location = session.projection.findLocation(blockId);
    if (source?.data.type !== "image" || !location) {
      session.reportError("图片已更改或删除，请重新选择后识别");
      return;
    }
    const capturedSource = JSON.stringify(source);
    const capturedLocation = JSON.stringify(location);
    const controller = new AbortController(); ocrAbort.current = controller;
    setBusy(true); setOcrProgress("正在读取图片…");
    try {
      const response = await fetch(assetUrl, { signal: controller.signal });
      if (!response.ok) throw new Error("无法读取图片资源");
      const text = await recognizeImageText(await response.blob(), controller.signal, setOcrProgress);
      if (controller.signal.aborted) return;
      if (JSON.stringify(session.projection.getBlock(blockId)) !== capturedSource
        || JSON.stringify(session.projection.findLocation(blockId)) !== capturedLocation) {
        throw new Error("识别期间图片已更改或删除，未插入过期结果，请重新识别");
      }
      const content: RichText = { text, runs: [] };
      const next = session.insertAfter(blockId, { type: "paragraph" }, {}, content);
      if (!next) throw new Error("无法插入识别结果");
      session.setActiveBlock(next);
    } catch (error) {
      if (!controller.signal.aborted) session.reportError(error);
    } finally {
      if (ocrAbort.current === controller) { ocrAbort.current = null; setOcrProgress(null); setBusy(false); }
    }
  };

  const compress = async () => {
    setBusy(true);
    try {
      const compressed = await compressAsset(assetUrl);
      await session.replaceImageAsset(blockId, compressed);
    } catch (error) {
      session.reportError(error);
    } finally {
      setBusy(false);
    }
  };

  const openPanel = (next: Exclude<ImagePanel, null>) => {
    if (panel === next) {
      if (next === "crop") commitTransform();
      if (next === "caption") commitCaption();
      if (next === "alt") commitAlt();
      setPanel(null);
      if (next === "crop") onCropEditingChange(false);
      return;
    }
    if (panel === "crop") {
      commitTransform();
      onCropEditingChange(false);
    }
    if (panel === "caption") commitCaption();
    if (panel === "alt") commitAlt();
    if (next === "crop") {
      onCropDraftChange(image.transform);
      onCropEditingChange(true);
    }
    if (next === "flip") setTransformDraft(image.transform);
    if (next === "caption" || next === "alt") suppressTextBlurCommitRef.current = false;
    if (next === "caption") setCaptionDraft(image.caption);
    if (next === "alt") setAltDraft(image.alt);
    setPanel(next);
  };
  const dismissPanel = useCallback((reason: "escape" | "outside-pointer") => {
    // An outside click/Escape cancels an unfinished object edit. Committed
    // toolbar actions still produce their semantic image command immediately.
    if (panel === "crop") {
      onCropDraftChange(null);
      onCropEditingChange(false);
    }
    if (panel === "caption" || panel === "alt") {
      suppressTextBlurCommitRef.current = true;
      if (reason === "escape") restoreImageFocus();
    }
    if (panel === "caption") setCaptionDraft(image.caption);
    if (panel === "alt") setAltDraft(image.alt);
    setTransformDraft(null);
    setPanel(null);
  }, [image.alt, image.caption, onCropDraftChange, onCropEditingChange, panel, restoreImageFocus]);
  useManagedOverlay({
    id: `image-tool-panel:${blockId}`,
    kind: "dialog",
    priority: 70,
    rootRef,
    enabled: panel !== null,
    onDismiss: dismissPanel,
  });
  return (
    <div ref={rootRef}>
    {ocrProgress && <div role="status">{ocrProgress}<button type="button" onClick={() => { ocrAbort.current?.abort(); setOcrProgress(null); }}>取消识别</button></div>}
    <Toolbar className="block-image__toolbar" density="compact" aria-label="图片工具栏">
      <ToolbarGroup aria-label="图片文件操作">
        <ToolbarButton aria-label="下载图片" title="下载图片" onClick={downloadAsset}>
          <Icon name="download" />
        </ToolbarButton>
      </ToolbarGroup>
      <ToolbarSeparator />
      <ToolbarGroup aria-label="图片变换">
        <ToolbarButton active={panel === "crop"} aria-label="裁剪图片" title="裁剪图片" onClick={() => openPanel("crop")}>
          <Icon name="crop" />
        </ToolbarButton>
        <ToolbarButton active={panel === "flip"} aria-label="翻转图片" title="翻转图片" onClick={() => openPanel("flip")}>
          <Icon name="flip" />
        </ToolbarButton>
        <ToolbarButton disabled={transformIsDefault(transform) && !image.originalAssetId} aria-label="恢复原图" title="恢复原图" onClick={reset}>
          <Icon name="restore" />
        </ToolbarButton>
      </ToolbarGroup>
      <ToolbarSeparator />
      <ToolbarGroup aria-label="图片内容操作">
        <ToolbarButton disabled={busy || !canExtractText} aria-label="提取图片文字" title={canExtractText ? "本地提取中英文文字，图片不会上传" : "此浏览器无法启动本地文字识别"} onClick={() => void extractText()}>
          <Icon name="text-extract" />
        </ToolbarButton>
        <ToolbarButton disabled={busy} aria-label="压缩图片" title="压缩图片" onClick={() => void compress()}>
          <Icon name="compress" />
        </ToolbarButton>
        <ToolbarButton active={panel === "caption"} aria-label="图片题注" title="图片题注" onClick={() => openPanel("caption")}>
          <Icon name="caption" />
        </ToolbarButton>
        <ToolbarButton active={panel === "alt"} aria-label="图片替代文本" title="图片替代文本" onClick={() => openPanel("alt")}>
          <Icon name="text" />
        </ToolbarButton>
      </ToolbarGroup>
      <ToolbarSeparator />
      <ToolbarGroup aria-label="图片危险操作">
        <ToolbarButton tone="danger" aria-label="删除图片" title="删除图片" onClick={() => session.deleteBlock(blockId)}>
          <Icon name="delete" />
        </ToolbarButton>
      </ToolbarGroup>

      {panel === "flip" && (
        <div className="block-image__tool-panel block-image__flip-panel" role="dialog" aria-label="翻转图片">
          <button
            type="button"
            onClick={() => {
              const next = { ...transform, flipHorizontal: !transform.flipHorizontal };
              setTransformDraft(null);
              session.setImageConfig(blockId, { transform: next });
            }}
          >
            水平翻转
          </button>
          <button
            type="button"
            onClick={() => {
              const next = { ...transform, flipVertical: !transform.flipVertical };
              setTransformDraft(null);
              session.setImageConfig(blockId, { transform: next });
            }}
          >
            垂直翻转
          </button>
        </div>
      )}
      {panel === "caption" && (
        <div className="block-image__tool-panel block-image__caption-panel" role="dialog" aria-label="图片题注">
          <label>
            <span>题注</span>
            <input
              autoFocus
              value={captionDraft}
              maxLength={512}
              placeholder="输入图片题注"
              onChange={(event) => setCaptionDraft(event.currentTarget.value)}
              onBlur={() => { if (!suppressTextBlurCommitRef.current) commitCaption(); }}
              onKeyDown={(event) => {
                event.stopPropagation();
                if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
                if (event.key === "Enter") {
                  event.preventDefault();
                  commitCaption();
                  restoreImageFocus();
                  setPanel(null);
                }
                if (event.key === "Escape") {
                  event.preventDefault();
                  setCaptionDraft(image.caption);
                  restoreImageFocus();
                  setPanel(null);
                }
              }}
            />
          </label>
        </div>
      )}
      {panel === "alt" && (
        <div className="block-image__tool-panel block-image__caption-panel" role="dialog" aria-label="图片替代文本">
          <label>
            <span>替代文本</span>
            <input
              autoFocus
              value={altDraft}
              maxLength={2048}
              placeholder="描述图片内容；装饰性图片可留空"
              onChange={(event) => setAltDraft(event.currentTarget.value)}
              onBlur={() => { if (!suppressTextBlurCommitRef.current) commitAlt(); }}
              onKeyDown={(event) => {
                event.stopPropagation();
                if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
                if (event.key === "Enter") {
                  event.preventDefault();
                  commitAlt();
                  restoreImageFocus();
                  setPanel(null);
                }
                if (event.key === "Escape") {
                  event.preventDefault();
                  setAltDraft(image.alt);
                  restoreImageFocus();
                  setPanel(null);
                }
              }}
            />
          </label>
        </div>
      )}
    </Toolbar>
    </div>
  );
}
