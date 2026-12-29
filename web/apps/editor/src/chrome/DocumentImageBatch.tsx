import { startFileDownload } from "../interaction/fileDownload.js";
import { useEffect, useRef, useState } from "react";
import { zipSync } from "fflate";
import { Button, Icon } from "@open-office/ui";
import { api } from "../api.js";
import type { BlockSessionApi } from "../hooks/useBlockSession.js";
import { AssetImage } from "../hooks/AssetImage.js";
import {
  defaults,
  documentImages,
  eligible,
  nameImages,
  prepareImage,
  qualities,
  safeBase,
  type ImageMode,
} from "./batchImages.js";
import "./documentImageBatch.css";

const tabs = { all: "全部", rename: "重命名", watermark: "水印", compress: "压缩" };
const bytes = (n: number) =>
  n < 1024 ? n + " B" : n < 1024 * 1024 ? (n / 1024).toFixed(1) + " KB" : (n / 1024 / 1024).toFixed(1) + " MB";

export function DocumentImageBatch({
  artifactId,
  title,
  mode: initial,
  session,
  readOnly,
  close,
}: {
  artifactId: string;
  title: string;
  mode: ImageMode;
  session: BlockSessionApi;
  readOnly: boolean;
  close: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  const job = useRef<AbortController | null>(null);
  const [mode, setMode] = useState(initial);
  const [options, setOptions] = useState(defaults);
  const [items, setItems] = useState(() => {
    const model = session.readDocumentModel();
    return model ? documentImages(model) : [];
  });
  const [selected, setSelected] = useState(() => new Set(items.map((item) => item.id)));
  const [loading, setLoading] = useState(items.length > 0);
  const [loadFailed, setLoadFailed] = useState(false);
  const [error, setError] = useState("");
  const [progress, setProgress] = useState("");
  const [list, setList] = useState(false);
  const [preview, setPreview] = useState(false);
  const [position, setPosition] = useState(0);
  const [result, setResult] = useState<{ src: string; size: number } | null>(null);
  const [previewError, setPreviewError] = useState("");
  const busy = Boolean(progress);
  useEffect(() => {
    const modal = dialog.current!;
    modal.showModal();
    let alive = true;
    if (loading)
      void api
        .listAssets(artifactId)
        .then((assets) => {
          if (!alive) return;
          const metadata = new Map(assets.map((asset) => [asset.assetId, asset]));
          if (items.some((item) => !metadata.has(item.assetId))) throw new Error("图片信息缺失");
          setItems((previous) =>
            previous.map((item) => {
              const asset = metadata.get(item.assetId);
              return asset ? { ...item, name: asset.fileName, size: asset.size, mime: asset.contentType } : item;
            }),
          );
          setLoading(false);
        })
        .catch(() => {
          if (alive) {
            setLoadFailed(true);
            setError("无法加载图片信息，请关闭后重试。");
            setLoading(false);
          }
        });
    return () => {
      alive = false;
      job.current?.abort();
      modal.close();
    };
  }, [artifactId]);
  const available = items.filter((item) => eligible(item, mode));
  const chosen = available.filter((item) => selected.has(item.id));
  const total = chosen.reduce((n, item) => n + item.size, 0);
  const names = nameImages(chosen, mode, options);
  const indexed = new Map(chosen.map((item, i) => [item.id, names[i]]));
  const invalid =
    loadFailed ||
    loading ||
    busy ||
    !chosen.length ||
    names.includes("") ||
    (mode === "watermark" && !options.watermark.trim());
  const switchMode = (next: ImageMode) => {
    if (!loadFailed) setError("");
    setPosition(0);
    setPreview(false);
    setMode(next);
  };
  const sample = preview ? chosen[position] : undefined;
  const src = sample && session.assetUrl(sample.assetId);
  const sampleName = sample && indexed.get(sample.id);
  useEffect(() => {
    setResult(null);
    setPreviewError("");
    if (!src || !sampleName || invalid) return;
    let url: string | undefined;
    const controller = new AbortController();
    const timer = window.setTimeout(async () => {
      try {
        const file = await prepareImage(src, sampleName, mode, options, controller.signal);
        if (controller.signal.aborted) return;
        url = URL.createObjectURL(file);
        setResult({ src: url, size: file.size });
      } catch (e) {
        if (!controller.signal.aborted) setPreviewError(e instanceof Error ? e.message : "无法预览图片");
      }
    }, 180);
    return () => {
      clearTimeout(timer);
      controller.abort();
      if (url) URL.revokeObjectURL(url);
    };
  }, [src, sampleName, mode, options, invalid]);
  const run = async (replace: boolean) => {
    if (job.current || invalid || (replace && (mode === "all" || readOnly))) return;
    const controller = (job.current = new AbortController());
    const { signal } = controller;
    setError("");
    try {
      const output: { id: string; expectedAssetId: string; file: File }[] = [];
      let processed = 0;
      for (const [i, item] of chosen.entries()) {
        signal.throwIfAborted();
        setProgress(`正在处理 ${i + 1} / ${chosen.length}`);
        const file = await prepareImage(session.assetUrl(item.assetId), names[i]!, mode, options, signal);
        processed += file.size;
        if (processed > 128 * 1024 * 1024) throw new Error("处理结果超过 128 MB，请分批选择。");
        if (replace && mode === "compress" && file.size >= item.size) continue;
        output.push({ id: item.id, expectedAssetId: item.assetId, file });
      }
      signal.throwIfAborted();
      if (replace) {
        if (!output.length) throw new Error("压缩后文件未变小，原图已保留。");
        setProgress("正在替换图片…");
        if (!(await session.replaceImageAssets(output, signal)))
          throw new Error("本次替换未完成，请检查图片和编辑权限后重试。");
      } else {
        const files: Record<string, Uint8Array> = Object.create(null);
        for (const { file } of output) files[file.name] = new Uint8Array(await file.arrayBuffer());
        signal.throwIfAborted();
        const zip = new Blob([new Uint8Array(zipSync(files, { level: 0 }))], { type: "application/zip" });
        const link = document.createElement("a");
        link.href = URL.createObjectURL(zip);
        link.download = (safeBase(title) || "文档") + "-图片.zip";
        startFileDownload(link);
        setTimeout(() => URL.revokeObjectURL(link.href), 30000);
      }
      if (!signal.aborted) close();
    } catch (e) {
      if (!signal.aborted) setError(e instanceof Error ? e.message : "图片操作失败");
    } finally {
      job.current = null;
      if (!signal.aborted) setProgress("");
    }
  };
  return (
    <dialog
      ref={dialog}
      aria-label="批量处理图片"
      className="doc-images"
      onCancel={(e) => {
        e.preventDefault();
        if (preview) setPreview(false);
        else close();
      }}
      onKeyDown={(e) => e.stopPropagation()}
    >
      <header>
        <h2>批量处理图片</h2>
        <Button size="sm" variant="ghost" aria-label="关闭批量处理" onClick={close}>
          <Icon name="close" />
        </Button>
      </header>
      <div className="doc-images__body">
        <section>
          <div className="doc-images__bar">
            <label>
              <input
                type="checkbox"
                aria-label="全选图片"
                disabled={!available.length || busy || loading || preview}
                checked={Boolean(available.length && chosen.length === available.length)}
                ref={(input) => {
                  if (input) input.indeterminate = chosen.length > 0 && chosen.length < available.length;
                }}
                onChange={(e) => setSelected(new Set(e.target.checked ? available.map((item) => item.id) : []))}
              />
              全选 ({available.length})
            </label>
            <span>
              已选 {chosen.length} 项 · {bytes(total)}
            </span>
            {!preview && (
              <Button size="sm" variant="ghost" disabled={busy} onClick={() => setList(!list)}>
                {list ? "网格视图" : "列表视图"}
              </Button>
            )}
            <Button
              size="sm"
              variant="ghost"
              disabled={!preview && (loading || busy || !chosen.length || loadFailed)}
              onClick={() => {
                setPosition(0);
                setPreview(!preview);
              }}
            >
              {preview ? "返回选择" : "预览"}
            </Button>
          </div>
          {preview ? (
            <div className="doc-images__preview">
              {result ? (
                <img src={result.src} alt="处理效果" />
              ) : (
                <span>{previewError || (invalid ? "请检查图片选择和处理选项" : "正在生成预览…")}</span>
              )}
              <div>
                <Button size="sm" disabled={position === 0} onClick={() => setPosition(position - 1)}>
                  上一张
                </Button>
                <span>
                  {sampleName}　{position + 1} / {chosen.length}　{result && bytes(result.size)}
                </span>
                <Button
                  size="sm"
                  disabled={position + 1 >= chosen.length}
                  onClick={() => setPosition(position + 1)}
                >
                  下一张
                </Button>
              </div>
            </div>
          ) : !items.length ? (
            <div className="doc-images__empty">
              <strong>文档中还没有图片</strong>
              <span>从“插入”添加图片后，可在这里批量处理。</span>
            </div>
          ) : (
            <div className={list ? "doc-images__grid is-list" : "doc-images__grid"}>
              {items.map((item, i) => (
                <label className="doc-images__item" key={item.id}>
                  <input
                    type="checkbox"
                    aria-label={`选择第 ${i + 1} 张图片`}
                    checked={indexed.has(item.id)}
                    disabled={busy || loading || !eligible(item, mode)}
                    onChange={(e) => {
                      const next = new Set(selected);
                      if (e.target.checked) next.add(item.id);
                      else next.delete(item.id);
                      setSelected(next);
                    }}
                  />
                  <AssetImage src={session.assetUrl(item.assetId)} alt="" loading="lazy" />
                  <span title={item.name}>
                    {mode === "rename" && indexed.has(item.id) ? indexed.get(item.id) : item.name}
                  </span>
                  <small>{eligible(item, mode) ? bytes(item.size) : "不支持此格式"}</small>
                </label>
              ))}
            </div>
          )}
        </section>
        <aside>
          <div role="group" aria-label="图片处理方式" className="doc-images__tabs">
            {(Object.keys(tabs) as ImageMode[]).map((key) => (
              <button
                type="button"
                key={key}
                disabled={busy}
                aria-pressed={key === mode}
                onClick={() => switchMode(key)}
              >
                {tabs[key]}
              </button>
            ))}
          </div>
          <fieldset disabled={busy}>
            {mode === "all" && (
              <>
                <legend>下载文档图片</legend>
                <p>按文档顺序打包所选图片，保留当前文件内容和格式。重名文件会自动编号。</p>
              </>
            )}
            {mode === "rename" && (
              <>
                <legend>命名规则</legend>
                <output>示例　{names[0] || "请选择命名规则"}</output>
                <label>
                  <input
                    type="checkbox"
                    checked={options.keepName}
                    onChange={(e) => setOptions({ ...options, keepName: e.target.checked })}
                  />
                  图片原名
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={options.custom}
                    onChange={(e) => setOptions({ ...options, custom: e.target.checked })}
                  />
                  自定义名称
                </label>
                <input
                  type="text"
                  placeholder="请输入"
                  maxLength={48}
                  disabled={!options.custom}
                  aria-label="自定义名称内容"
                  value={options.prefix}
                  onChange={(e) => setOptions({ ...options, prefix: e.target.value })}
                />
                <label>
                  <input
                    type="checkbox"
                    checked={options.number}
                    onChange={(e) => setOptions({ ...options, number: e.target.checked })}
                  />
                  数字编号
                </label>
                {options.number &&
                  [false, true].map((last) => (
                    <label key={String(last)}>
                      <input
                        type="radio"
                        name="numberOrder"
                        checked={options.numberLast === last}
                        onChange={() => setOptions({ ...options, numberLast: last })}
                      />
                      {last ? "编号在最后面" : "编号在最前面"}
                    </label>
                  ))}
              </>
            )}
            {mode === "watermark" && (
              <>
                <legend>选择水印样式</legend>
                <input
                  type="text"
                  aria-label="水印文字"
                  placeholder="输入水印文字"
                  maxLength={64}
                  value={options.watermark}
                  onChange={(e) => setOptions({ ...options, watermark: e.target.value })}
                />
                {[false, true].map((tiled) => (
                  <label key={String(tiled)}>
                    <input
                      type="radio"
                      name="markStyle"
                      checked={options.tiled === tiled}
                      onChange={() => setOptions({ ...options, tiled })}
                    />
                    {tiled ? "斜向平铺" : "居中"}
                  </label>
                ))}
                <p>在每帧添加文字水印。静态图片输出 PNG。</p>
              </>
            )}
            {mode === "compress" && (
              <>
                <legend>按品质压缩</legend>
                {(Object.keys(qualities) as (keyof typeof qualities)[]).map((quality) => (
                  <label key={quality}>
                    <input
                      type="radio"
                      name="compression"
                      checked={options.quality === quality}
                      onChange={() => setOptions({ ...options, quality })}
                    />
                    {quality}
                  </label>
                ))}
                <p>保留像素尺寸，静态图片转为 WebP。若文件未变小，保留原图。</p>
              </>
            )}
            {(mode === "compress" || mode === "watermark") && (
              <>
                <label>
                  <input
                    type="checkbox"
                    checked={options.gifAsPng}
                    onChange={() => setOptions({ ...options, gifAsPng: !options.gifAsPng })}
                  />
                  GIF 也转为 APNG
                </label>
                <p>动态 PNG 和动态 WebP 输出 APNG，保留半透明效果。GIF 默认保留格式，颜色可能变化。最多 240 帧，累计不超过 3200 万像素。</p>
              </>
            )}
            {mode !== "all" && <p>{readOnly ? "当前文档仅可下载。" : "替换后可一次撤销，原图仍可恢复。"}</p>}
          </fieldset>
        </aside>
      </div>
      <footer>
        <span role={error ? "alert" : "status"}>{error || progress || (loading ? "加载中…" : "")}</span>
        <Button
          size="sm"
          variant="secondary"
          disabled={invalid || readOnly || mode === "all"}
          onClick={() => void run(true)}
        >
          批量替换原图
        </Button>
        <Button size="sm" variant="primary" disabled={invalid} onClick={() => void run(false)}>
          批量下载图片
        </Button>
      </footer>
    </dialog>
  );
}
