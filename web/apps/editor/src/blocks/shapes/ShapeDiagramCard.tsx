import { FloatingTools } from "./FloatingTools.js";
import { observeFloating, floatingFrames, signedOffset } from "./floating.js";
import { connections } from "./connections.js";
import { layer } from "./connectionLayer.js";
import { ConnectionTools } from "./ConnectionTools.js";
import { shapeGroups } from "../../interaction/shapeGroups.js";
import { frameMoveCommands } from "../../interaction/frameMove.js";
import { BoxText, MoveFrame, TextTools } from "./FrameTools.js";
import { useLayoutEffect, useRef, useState } from "react";
import type { BlockExtension } from "@open-office/schema/artifact";
import type { BlockSessionApi } from "../../hooks/useBlockSession.js";
import {
  shapeSettings,
  shapeActionUrl,
  offsetStyle,
  shapeSize,
  shapeSvg,
  type ShapePatch,
} from "./shapeView.js";
import "./shapes.css";

interface Props {
  blockId: string;
  ext: BlockExtension;
  session: BlockSessionApi;
  selected: boolean;
  onSelectObject?: () => void;
}

export function ShapeDiagramCard({
  blockId,
  ext,
  session,
  selected,
  onSelectObject,
}: Props) {
  const locked = session.state.editingLocked;
  const host = useRef<HTMLDivElement>(null);
  const [focused,setFocused] = useState(false);
  const [preview, setPreview] = useState<ShapePatch>({});
  const drag = useRef<{
    x: number;
    y: number;
    w: number;
    h: number;
    scale: number;
    angle: number;
    original: unknown;
  } | null>(null);
  const settings = shapeSettings(ext.raw);
  const box = settings.textBox;
  const name = box ? "文本框" : "形状";
  const placement = { ...settings, ...preview };
  const rotated = settings.angle % 180 !== 0;
  const width = preview.width ?? settings.width,
    height = preview.height ?? settings.height;
  useLayoutEffect(() => {
    host.current?.replaceChildren(
      shapeSvg({
        ...shapeSettings(ext.raw),
        ...preview,
        offsetX: 0,
        offsetY: 0,
      }),
    );
  }, [ext.raw, preview]);
  const root = !session.projection.findLocation(blockId)?.parentId;
  const frame = useRef<HTMLDivElement>(null);
  useLayoutEffect(()=>{
    const links = connections(blockId, settings.raw.connections);
    const element = frame.current;
    const page = element?.closest(".block-editor__page");
    if (root && element && page && links.length) return layer(page).attach(element,{links,color:settings.stroke});
  },[root,blockId,settings.raw.connections,settings.stroke]);
  const card = useRef<HTMLDivElement>(null);
  const float = root ? settings.floating : null;
  useLayoutEffect(()=>{
    if (card.current && float) return observeFloating(card.current,float);
  },[root, ext.raw]);
  const grouped = Array.isArray(settings.raw.groupMembers);
  const [link,setLink] = useState<{original:string; value:string}>();
  function regroup(split: boolean) {
    const model = session.readDocumentModel();
    if (locked || !model || !root) return;
    const commands = shapeGroups(model).group(blockId,split);
    if (commands.length) session.insertCommandBatch(commands);
    else session.reportError("请选择同一节里相邻且未环绕的形状或文本框。每组最多 32 个。");
  }
  function apply(patch: ShapePatch, drop?: { id: string; after: boolean }) {
    const data = session.projection.getBlock(blockId)?.data;
    if (locked || data?.type !== "extension" || data.data.typeId !== "oo.shape")
      return;
    const current = shapeSettings(data.data.raw);
    const keys = Object.keys(patch) as (keyof ShapePatch)[];
    if (keys.some(k => k !== "floating" && settings[k] !== current[k]) ||
        JSON.stringify(settings.floating)!==JSON.stringify(current.floating)) return;
    const commands: Parameters<BlockSessionApi["insertCommandBatch"]>[0] = [];
    if (root && (drop || patch.offsetX !== undefined || patch.offsetY !== undefined) && grouped &&
        keys.every(key => key === "offsetX" || key === "offsetY" || key === "align")) {
      const model = session.readDocumentModel();
      if (!model) return;
      try {
        const moves = shapeGroups(model).move(blockId, patch, drop);
        if (moves === null) return session.reportError("组合成员已变化，请先解除组合。");
        if (moves.length) session.insertCommandBatch(moves);
      } catch (error) {
        session.reportError(error instanceof Error ? error.message : "组合移动失败。");
      }
      return;
    }
    if (drop) {
      const model = session.readDocumentModel();
      if (!model || !model.root.includes(drop.id) || !model.root.includes(blockId)) return;
      const target = shapeGroups(model).members(drop.id);
      const move = frameMoveCommands(model, blockId, drop.after ? target.at(-1)! : target[0]!, drop.after);
      if (!move) {
        session.reportError("当前节仅有这一个对象，请先添加一段正文再移动。");
        return;
      }
      commands.push(...move);
    }
    if (keys.some(k => k==="floating" ? JSON.stringify(current.floating)!==JSON.stringify(patch.floating) : current[k] !== patch[k])) {
      const raw = { ...current.raw, ...patch };
      if (patch.floating===null) delete raw.floating;
      commands.push({
        type: "setExtensionData",
        blockId,
        data: { typeId: "oo.shape", raw },
      });
    }
    if (commands.length) session.insertCommandBatch(commands);
  }
  function dimension(field: "width" | "height") {
    const name = field === "width" ? "宽" : "高";
    return (
      <label>
        {name}
        <input
          key={settings[field]}
          type="number"
          aria-label={(box ? "文本框" : "形状") + name + "度"}
          min={32}
          max={960}
          defaultValue={settings[field]}
          onKeyDown={finish}
          onBlur={(e) => {
            const input = e.currentTarget;
            const value = Number.isFinite(input.valueAsNumber)
              ? shapeSize(input.valueAsNumber)
              : settings[field];
            input.value = String(value);
            apply({ [field]: value });
          }}
        />
      </label>
    );
  }
  function finish(e: React.KeyboardEvent<HTMLInputElement>) {
    if (e.nativeEvent.isComposing) return;
    if (e.key === "Escape")
      e.currentTarget.value = e.currentTarget.defaultValue;
    if (e.key === "Enter" || e.key === "Escape") {
      e.preventDefault();
      e.currentTarget.blur();
    }
  }
  function swatch(key: "fill" | "stroke" | "ink", label: string) {
    return (
      <label>
        {label}
        <input
          aria-label={name + label + "颜色"}
          type="color"
          value={settings[key]}
          onChange={(e) =>
            apply({
              [key]: e.target.value,
              ...(key === "fill" ? { noFill: false } : {}),
              ...(key === "stroke" && box ? { noStroke: false } : {}),
            })
          }
        />
      </label>
    );
  }
  function sizeAt(x: number, y: number) {
    const d = drag.current;
    if (!d || locked || d.original !== ext.raw) return null;
    const dx = (x - d.x) / d.scale,
      dy = (y - d.y) / d.scale;
    return {
      width: shapeSize(d.w + (d.angle % 180 ? dy : dx)),
      height: shapeSize(d.h + (d.angle % 180 ? dx : dy)),
    };
  }
  function cancel() {
    drag.current = null;
    setPreview({});
  }
  return (
    <div
      ref={card}
      data-floating-layer={float ? float.behind ? "behind" : "front" : undefined}
      className={"block-shape-card" + (selected ? " is-selected" : "")}
      data-frame-wrap={
        root && settings.wrapSide !== "none" ? settings.wrapSide : undefined
      }
      role="group"
      aria-label={box ? "文本框块" : "形状图形块"}
      tabIndex={0}
      onBlur={e=>{if(!e.currentTarget.contains(e.relatedTarget))setFocused(false);}}
      onFocus={(e) => {
        setFocused(true);
        if (e.target === e.currentTarget) onSelectObject?.();
      }}
      onPointerDown={(e) => {
        if ((e.target as Element).closest("input,button,select,label,textarea,a"))
          return;
        e.currentTarget.focus();
        onSelectObject?.();
      }}
    >
      {float && !locked && (
        <button type="button" className="shape-layer-grip"
          title="选择浮动对象并调整位置" aria-label="浮动对象锚点"
          onClick={(e) => { e.stopPropagation(); card.current?.focus(); }}>
          <svg width="15" height="15" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeLinejoin="round" aria-hidden="true">
            <path d="M8 1 15 5 8 9 1 5Z M1 8 8 12 15 8 M1 11 8 15 15 11"/>
          </svg>
        </button>
      )}
      <div
        className="shape-frame"
        ref={frame}
        data-shape-frame={root ? blockId : undefined}
        style={{
          width: rotated ? height : width,
          marginTop: placement.offsetY,
          marginInline:
            placement.align === "left"
              ? offsetStyle(rotated ? height : width, placement.offsetX) +
                " auto"
              : placement.align === "right"
                ? "auto 0"
                : "auto",
        }}
      >
        <div ref={host} />
        {!locked && (
          <MoveFrame
            settings={settings}
            apply={apply}
            root={root}
            moveBy={(delta) => {
              if (!root) return session.moveBlockByOffset(blockId, delta);
              const model = session.readDocumentModel();
              if (!model) return;
              const adjacent = shapeGroups(model).adjacent(blockId, delta);
              if (adjacent) apply({}, { id: adjacent, after: delta > 0 });
            }}
          />
        )}
        {box && !locked && (
          <BoxText
            settings={settings}
            apply={apply}
            onSelect={onSelectObject}
          />
        )}
        {!locked && (
          <button
            type="button"
            className="shape-resize"
            aria-label={"调整" + name + "大小"}
            title="拖动调整大小，方向键微调"
            onPointerDown={(e) => {
              if (e.button !== 0) return;
              const scale =
                host.current!.getBoundingClientRect().width /
                (rotated ? height : width);
              if (!scale) return;
              e.currentTarget.setPointerCapture(e.pointerId);
              drag.current = {
                x: e.clientX,
                y: e.clientY,
                w: width,
                h: height,
                scale,
                angle: settings.angle,
                original: ext.raw,
              };
            }}
            onPointerMove={(e) => {
              const size = sizeAt(e.clientX, e.clientY);
              if (size) setPreview(size);
            }}
            onPointerUp={(e) => {
              const size = sizeAt(e.clientX, e.clientY);
              cancel();
              if (size) apply(size);
            }}
            onPointerCancel={cancel}
            onLostPointerCapture={cancel}
            onKeyDown={(e) => {
              if (e.key === "Escape") {
                cancel();
                return;
              }
              if (
                !["ArrowRight", "ArrowLeft", "ArrowUp", "ArrowDown"].includes(
                  e.key,
                )
              )
                return;
              e.preventDefault();
              e.stopPropagation();
              const key =
                ["ArrowLeft", "ArrowRight"].includes(e.key) !== rotated
                  ? "width"
                  : "height";
              const sign =
                e.key === "ArrowLeft" || e.key === "ArrowUp" ? -1 : 1;
              apply({
                [key]: shapeSize(settings[key] + sign * (e.shiftKey ? 10 : 1)),
              });
            }}
          />
        )}
      </div>
      {settings.actionUrl && <a href={settings.actionUrl} className="shape-action-link" target="_blank" rel="noopener noreferrer"
        onClick={event=>event.stopPropagation()} title={settings.actionUrl}>打开链接 · {new URL(settings.actionUrl).host} ↗</a>}
      {!locked && (
        <div
          className="shape-bar"
          role="group"
          aria-label={name + "格式"}
          onClick={(e) => e.stopPropagation()}
        >
          <strong>{box ? "文本框" : settings.preset.name}</strong>
          {root && !float && settings.wrapSide === "none" && <button type="button" onClick={()=>regroup(false)}
            aria-label="与下一形状组合" aria-description="与同一节中紧随其后的形状或文本框组合，支持一起拖动和调整顺序">与下一形状组合</button>}
          {root && <ConnectionTools source={blockId} session={session} frame={frame} before={settings.raw.connections} />}
          {root && grouped && <button type="button" onClick={()=>regroup(true)}>解除组合</button>}
          <button type="button" aria-expanded={!!link} onClick={()=>setLink(link ? undefined : {original:settings.actionUrl,value:settings.actionUrl})}>链接动作</button>
          {link && <>
            <input type="url" aria-label="形状链接地址" maxLength={2048} value={link.value} placeholder="https://"
              onChange={e=>setLink({...link,value:e.target.value})}
              onKeyDown={e=>{ if (e.key==="Escape") {e.stopPropagation();setLink(undefined);} }}/>
            <button type="button" disabled={link.original!==settings.actionUrl || !shapeActionUrl(link.value)}
              onClick={()=>{apply({actionUrl:shapeActionUrl(link.value)});setLink(undefined);}}>应用链接</button>
            {link.original && <button type="button" disabled={link.original!==settings.actionUrl}
              onClick={()=>{apply({actionUrl:""});setLink(undefined);}}>删除链接</button>}
            {link.original!==settings.actionUrl && <span role="alert">链接已变化，请重新打开设置。</span>}
            {link.value && !shapeActionUrl(link.value) && <span role="alert">请输入不含账号密码的 HTTP 或 HTTPS 地址。</span>}
          </>}
          {box ? (
            <TextTools settings={settings} apply={apply} />
          ) : (
            <input
              key={settings.label}
              type="text"
              aria-label="形状文字"
              placeholder="添加文字"
              defaultValue={settings.label}
              onKeyDown={finish}
              onBlur={(e) => {
                apply({ label: e.currentTarget.value });
                setPreview({});
              }}
              onChange={(e) => setPreview({ label: e.target.value })}
            />
          )}
          {dimension("width")}
          {dimension("height")}
          {root && (
            <select
              aria-label={name + "文字环绕"} disabled={grouped}
              value={float ? float.behind ? "behind" : "front" : settings.wrapSide}
              onChange={(e) => {
                const wrapSide = e.target.value;
                if (wrapSide === "front" || wrapSide === "behind") {
                  const model=session.readDocumentModel();
                  if (!model || !frame.current || !card.current || grouped) return;
                  const bounds=card.current.getBoundingClientRect();
                  const scale=bounds.width/card.current.offsetWidth||1;
                  const x=signedOffset((frame.current.getBoundingClientRect().left-bounds.left)/scale);
                  const behind=wrapSide==="behind";
                  const peers=floatingFrames(model,blockId).filter(p=>p.frame.behind===behind);
                  const order=Math.min((peers.at(-1)?.frame.order??0)+1,2147483000);
                  apply({wrapSide:"none",align:"left",offsetX:0,offsetY:0,
                    floating:{...(float??{x,y:settings.offsetY,relativeH:"column",relativeV:"paragraph"}),behind,order}});
                  return;
                }
                apply({
                  floating:null,
                  wrapSide,
                  align: wrapSide === "none" ? settings.align : wrapSide,
                  offsetX: 0,
                  offsetY: 0,
                });
              }}
            >
              <option value="none">上下型环绕</option>
              <option value="left">对象居左，文字在右</option>
              <option value="right">对象居右，文字在左</option>
              <option value="front">浮于文字上方</option>
              <option value="behind">衬于文字下方</option>
            </select>
          )}
          {float && (selected || focused) && <FloatingTools session={session} id={blockId} frame={frame} value={float} apply={apply} />}
          <select
            aria-label={name + "对齐"}
            value={float?.alignH ?? settings.align}
            onChange={(e) =>
              float ? apply({floating:{...float,x:0,alignH:e.target.value as "left"|"right"|"center"}}) : apply({
                align: e.target.value,
                offsetX: 0,
                ...(settings.wrapSide !== "none"
                  ? {
                      wrapSide:
                        e.target.value === "center" ? "none" : e.target.value,
                    }
                  : {}),
              })
            }
          >
            <option value="left">左对齐</option>
            <option value="center">居中</option>
            <option value="right">右对齐</option>
          </select>
          <button
            type="button"
            onClick={() =>
              apply({
                wrapSide: "none",
                ...(float ? {floating:null} : {}),
                offsetX: 0,
                offsetY: 0,
                align: box ? "left" : "center",
              })
            }
          >
            重置位置
          </button>
          {settings.preset.path && (
            <>
              {swatch("fill", "填充")}
              <button
                type="button"
                aria-pressed={settings.noFill}
                onClick={() => apply({ noFill: !settings.noFill })}
              >
                无填充
              </button>
            </>
          )}
          {swatch("stroke", "轮廓")}
          {swatch("ink", "文字")}
          <select
            aria-label={name + "线宽"}
            value={settings.weight}
            onChange={(e) => apply({ weight: Number(e.target.value) })}
          >
            {[1, 2, 3, 4, 6].map((n) => (
              <option key={n} value={n}>
                {n} px
              </option>
            ))}
          </select>
          <button
            type="button"
            aria-pressed={settings.dashed}
            onClick={() => apply({ dashed: !settings.dashed })}
          >
            虚线
          </button>
          {!box && (
            <>
              <button
                type="button"
                onClick={() => apply({ angle: (settings.angle + 90) % 360 })}
              >
                右转 90°
              </button>
              <button
                type="button"
                aria-pressed={settings.flipX}
                onClick={() => apply({ flipX: !settings.flipX })}
              >
                水平翻转
              </button>
              <button
                type="button"
                aria-pressed={settings.flipY}
                onClick={() => apply({ flipY: !settings.flipY })}
              >
                垂直翻转
              </button>
            </>
          )}
          <button
            type="button"
            aria-label={"删除" + name + "块"}
            onClick={() => session.deleteBlock(blockId)}
          >
            删除
          </button>
        </div>
      )}
    </div>
  );
}
