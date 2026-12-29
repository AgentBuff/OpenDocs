import { useRef, useState, type PointerEvent } from "react";
import { Button, Checkbox, Input } from "@open-office/ui";
import type { BuiltinPresentationNodeAction } from "@open-office/presentation-ui";
import type { PresentationV5Node, PresentationV5NodeKind } from "@open-office/schema";
import { api } from "../api.js";
import { useAssetSource } from "../hooks/useAssetSource.js";
import { adjustCrop, centeredCrop, edges, emptyCrop, equalCrop, handles, mirrored, reframed, sourceWindow, type Crop, type Handle } from "./imageCrop.js";
import { isUsableTransform } from "./presentationInspectorValues.js";

const labels = { left: "左侧", right: "右侧", top: "顶部", bottom: "底部" };
const percent = (v: number) => Number((100 * v).toFixed(3)).toString();
const fields = (c: Crop) => ({ left: percent(c.left), right: percent(c.right), top: percent(c.top), bottom: percent(c.bottom) });

function CropWindow({ src, aspect, crop, flipH, flipV, disabled, onChange }: {
  src: string; aspect: number; crop: Crop; flipH: boolean; flipV: boolean; disabled: boolean; onChange: (c: Crop) => void;
}) {
  const drag = useRef<{ pointer: number; x: number; y: number; handle: Handle; initial: Crop } | null>(null);
  function start(event: PointerEvent<HTMLButtonElement>, handle: Handle) {
    if (disabled || event.button !== 0 || drag.current) return;
    event.currentTarget.setPointerCapture(event.pointerId);
    drag.current = { pointer: event.pointerId, x: event.clientX, y: event.clientY, handle, initial: crop };
    event.preventDefault();
  }
  return <div className="ppt-crop-preview">
    <div className="ppt-crop-source" style={{ aspectRatio: aspect, width: `min(100%, ${aspect * 172}px)` }}
      onPointerMove={event => {
        const move = drag.current;
        if (!move || disabled || move.pointer !== event.pointerId) return;
        const { width, height } = event.currentTarget.getBoundingClientRect();
        onChange(adjustCrop(move.initial, move.handle, (event.clientX - move.x) / width, (event.clientY - move.y) / height));
      }}
      onPointerCancel={() => { if (drag.current) onChange(drag.current.initial); drag.current = null; }}
      onLostPointerCapture={() => { drag.current = null; }}>
      <img alt="裁剪预览" src={src || undefined} draggable={false} style={{ transform: `scale(${flipH ? -1 : 1}, ${flipV ? -1 : 1})` }} />
      <div className="ppt-crop-box" style={{ inset: `${percent(crop.top)}% ${percent(crop.right)}% ${percent(crop.bottom)}% ${percent(crop.left)}%` }}>
        {(Object.keys(handles) as Handle[]).reverse().map(handle => {
          const label = handle === "move" ? handles.move : "裁剪" + handles[handle];
          return <button type="button" key={handle} aria-label={label} title={label + "，可用方向键微调"} disabled={disabled}
            data-handle={handle} onPointerDown={event => start(event, handle)}
            onKeyDown={event => {
              const dx = Number(event.key === "ArrowRight") - Number(event.key === "ArrowLeft");
              const dy = Number(event.key === "ArrowDown") - Number(event.key === "ArrowUp");
              if (!dx && !dy) return;
              event.preventDefault();
              event.stopPropagation();
              const step = event.shiftKey ? 0.1 : 0.01;
              onChange(adjustCrop(crop, handle, dx * step, dy * step));
            }} />;
        })}
      </div>
    </div>
  </div>;
}

export function ImageInspector({ node, disabled, canEditImage, canCrop, artifactId, onAction, onReplace }: {
  node: PresentationV5Node & { kind: Extract<PresentationV5NodeKind, { type: "image" }> };
  disabled: boolean; canEditImage: boolean; canCrop: boolean; artifactId: string;
  onReplace?: (file: File) => void;
  onAction: (action: BuiltinPresentationNodeAction, value?: unknown) => void;
}) {
  const picker = useRef<HTMLInputElement>(null);
  const image = node.kind.data;
  const asset = useAssetSource(api.assetUrl(artifactId, image.assetId));
  const original = useAssetSource(image.originalAssetId ? api.assetUrl(artifactId, image.originalAssetId) : "");
  const [caption, setCaption] = useState(image.caption ?? "");
  const [flipH, setFlipH] = useState(image.flipH);
  const [flipV, setFlipV] = useState(image.flipV);
  const [values, setValues] = useState(() => fields(mirrored(image.crop, image.flipH, image.flipV)));
  const raw = { left: +values.left / 100, top: +values.top / 100, right: +values.right / 100, bottom: +values.bottom / 100 };
  const shown = mirrored(image.crop, flipH, flipV);
  const crop = edges.every(edge => values[edge] === percent(shown[edge])) ? image.crop : mirrored(raw, flipH, flipV);
  const valid = edges.every(edge => values[edge] !== "" && Number.isFinite(raw[edge]) && raw[edge] >= 0)
    && raw.left + raw.right < 1 && raw.top + raw.bottom < 1;
  const usable = valid && (equalCrop(crop, image.crop) || isUsableTransform(reframed(node.transform, image, { ...image, crop, flipH, flipV })));
  const changed = !equalCrop(crop, image.crop) || flipH !== image.flipH || flipV !== image.flipV || caption !== (image.caption ?? "");
  const old = sourceWindow(image.crop);
  const aspect = node.transform.width * old.height / (node.transform.height * old.width);
  const restore = () => {
    setValues(fields(mirrored(image.crop, image.flipH, image.flipV)));
    setCaption(image.caption ?? "");
    setFlipH(image.flipH);
    setFlipV(image.flipV);
  };
  return <section className="presentation-studio__inspector-section ppt-image-settings" aria-label="图片设置">
    <div className="ppt-crop-row"><h3>图片</h3><a className="presentation-studio__inspector-link" href={(image.originalAssetId ? original : asset) || undefined} download>下载原始图片</a></div>
    {canEditImage && <>
      {canCrop && <>
        <CropWindow src={asset} aspect={aspect} crop={valid ? raw : shown} flipH={flipH} flipV={flipV} disabled={disabled}
          onChange={c => setValues(fields(c))} />
        <div className="ppt-crop-row" role="group" aria-label="居中裁剪">
          {([[1, 1], [4, 3], [16, 9]] as const).map(([w, h]) =>
            <Button type="button" key={w} variant="secondary" size="sm" aria-label={`裁剪为 ${w}:${h}`} disabled={disabled}
              onClick={() => setValues(fields(centeredCrop(aspect, w / h)))}>{w}:{h}</Button>)}
          <Button type="button" variant="secondary" size="sm" disabled={disabled} onClick={() => setValues(fields(emptyCrop))}>重置裁剪</Button>
        </div>
        <fieldset className="presentation-studio__image-crop" disabled={disabled}>
          <legend>裁去比例（%）</legend>
          {edges.map(edge => <label key={edge}>{labels[edge]}<Input type="number" aria-label={labels[edge] + "裁剪百分比"}
            min="0" max="99.999" step="0.001" value={values[edge]} onChange={event => setValues({ ...values, [edge]: event.target.value })} /></label>)}
        </fieldset>
        {!usable && <p role="alert">{valid ? "裁剪区域太小，请扩大选区。" : "请填写非负百分比，左右、上下之和均需小于 100%。"}</p>}
      </>}
      <div className="ppt-crop-row">
        <Checkbox checked={flipH} disabled={disabled || !valid} onChange={event => {
          setFlipH(event.target.checked); setValues(fields(mirrored(raw, true, false)));
        }}>水平翻转</Checkbox>
        <Checkbox checked={flipV} disabled={disabled || !valid} onChange={event => {
          setFlipV(event.target.checked); setValues(fields(mirrored(raw, false, true)));
        }}>垂直翻转</Checkbox>
      </div>
      <label>题注<Input value={caption} disabled={disabled} onChange={event => setCaption(event.target.value)} /></label>
      <div className="ppt-crop-row">
        <Button type="button" size="sm" disabled={disabled || !usable || !changed}
          onClick={() => onAction("image.config", { ...image, crop, flipH, flipV, caption: caption || null })}>应用图片设置</Button>
        <Button type="button" variant="secondary" size="sm" disabled={disabled || (!changed && valid)} onClick={restore}>取消修改</Button>
      </div>
      {onReplace && <>
        <input type="file" accept="image/*" hidden ref={picker} disabled={disabled || changed}
          onChange={event => {
            const file = event.currentTarget.files?.[0];
            event.currentTarget.value = "";
            if (file) onReplace(file);
          }} />
        <Button type="button" size="sm" variant="secondary" disabled={disabled || changed}
          title={changed ? "请先应用或取消修改" : "更换图片，保留位置、大小、裁剪和翻转"}
          aria-label="替换图片" onClick={() => picker.current?.click()}>替换图片</Button>
      </>}
      {(image.originalAssetId || image.flipH || image.flipV || !equalCrop(image.crop, emptyCrop)) &&
        <Button type="button" variant="secondary" size="sm" disabled={disabled || (!canCrop && !equalCrop(image.crop, emptyCrop))}
          onClick={() => onAction("image.config", { ...image, assetId: image.originalAssetId ?? image.assetId, originalAssetId: null, crop: emptyCrop, flipH: false, flipV: false })}>恢复原图</Button>}
    </>}
  </section>;
}
