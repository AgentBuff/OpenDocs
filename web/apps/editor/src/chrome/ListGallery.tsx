import { useRef, useState, useLayoutEffect, type MouseEventHandler, type ReactNode } from "react";
import { Portal } from "@open-office/ui";
import { projectListLabels } from "@open-office/document-engine";
import type {
  ListKind,
  ListLevel,
  ListPresentation,
} from "@open-office/schema/artifact";
import {
  bulletPresets,
  numberPresets,
  listLabel,
  markerStyle,
} from "../blocks/listMarkers.js";
import {
  sameLevels,
  symbolLists,
  numberedLists,
  decimalComma,
  autoNumbering,
  changeAutoNumbering,
  formats,
  glyphs,
  definition,
  type ListPreset,
} from "../blocks/outlinePresets.js";
import type { ParagraphFormatIntent } from "../toolbar/paragraphCommands.js";
import "./listGallery.css";

type Props = {
  kind: ListKind;
  current: ListPresentation | null;
  apply: (value: ParagraphFormatIntent) => void;
};
function Tile({
  name,
  labels,
  chosen,
  onClick,
  flat = false,
}: {
  name: string;
  labels?: string[];
  chosen: boolean;
  flat?: boolean;
  onClick: MouseEventHandler<HTMLButtonElement>;
}) {
  return (
    <button
      type="button"
      role="menuitemradio"
      aria-label={name}
      aria-checked={chosen}
      title={name}
      onClick={onClick}
      className="list-tile"
    >
      {labels
        ? labels.map((text, i) => (
            <span
              key={i}
              style={{ paddingInlineStart: flat ? 0 : [0, 10, 20, 0][i] }}
            >
              {text}
              <i />
            </span>
          ))
        : "无"}
    </button>
  );
}
export function ListGallery({
  kind,
  current,
  apply,
  custom,
  previous,
}: Props & { custom: () => void; previous?: ListPresentation | null }) {
  const bullet = kind === "bullet";
  const [auto, setAuto] = useState(autoNumbering);
  const [hint, setHint] = useState("");
  const active = current?.kind === kind ? current : null;

  const tile = (preset: ListPreset, single = false) => {
    const { name, levels, flat } = preset;
    return (
      <Tile
        key={name}
        name={name}
        chosen={sameLevels(levels, active?.levels)}
        labels={projectListLabels(levels, single ? [0, 0, 0] : [0, 1, 2, 0])}
        flat={flat || single}
        onClick={(event) => apply({
          type: "list", kind, levels,
          restartOnFormatChange: !bullet && !single && !event.shiftKey,
        })}
      />
    );
  };
  const simple = (index: number) => {
    const [marker, , name] = (bullet ? bulletPresets : numberPresets)[index];
    const item: ListPresentation = {
      kind,
      level: 0,
      ...(marker ? { marker } : {}),
    };
    return (
      <Tile
        flat
        key={name}
        name={name}
        chosen={
          !!active && !active.levels && (active.marker ?? null) === marker
        }
        labels={[1, 2, 3].map((i) => listLabel(item, i))}
        onClick={() => apply({ type: "list", kind, marker })}
      />
    );
  };
  const none = (name: string) => (
    <Tile
      name={name}
      chosen={false}
      onClick={() => apply({ type: "removeList" })}
    />
  );
  return (
    <div
      className="list-gallery"
      role="menu"
      aria-label={bullet ? "项目符号库" : "数字编号库"}
      onMouseDown={(e) => e.preventDefault()}
      onPointerOver={(e) =>
        setHint((e.target as HTMLElement).closest("button")?.title ?? "")
      }
      onFocus={(e) => setHint(e.target.title)}
      onKeyDown={(e) => {
        const items = Array.from(e.currentTarget.querySelectorAll("button"));
        const i = items.indexOf(e.target as HTMLButtonElement);
        const step = (
          { ArrowDown: 3, ArrowUp: -3, ArrowLeft: -1, ArrowRight: 1 } as Record<
            string,
            number
          >
        )[e.key];
        if (step === undefined || i < 0) return;
        e.preventDefault();
        e.stopPropagation();
        items[Math.max(0, Math.min(items.length - 1, i + step))].focus();
      }}
    >
      <div className="list-caption">
        {bullet ? "项目符号" : "编号"}
        <span>{hint}</span>
      </div>
      {bullet ? (
        <>
          <div className="list-grid">
            {none("无项目符号")}
            {symbolLists.map((p) => tile(p))}
          </div>
          <div className="list-caption">单级符号</div>
          <div className="list-grid simple">
            {bulletPresets.map((_, i) => simple(i))}
          </div>
        </>
      ) : (
        <>
          <div className="list-grid">
            {none("无编号")}
            {simple(3)}
            {simple(4)}
            {tile(decimalComma, true)}
            {[1, 2, 5, 6, 7].map(simple)}
          </div>
          <div className="list-caption">
            多级编号
            {active?.levels && <span>按住 Shift 选择可保留层级</span>}
          </div>
          <div className="list-grid">
            {none("无多级编号")}
            {numberedLists.map((p) => tile(p))}
          </div>
          {previous && <button type="button" role="menuitem" className="list-custom"
            aria-label={active?.continuePrevious ? "重新开始编号" : "继续前一列表"}
            onClick={() => apply({ type: "resumeNumbering", list: active?.continuePrevious ? null : previous })}>
            {active?.continuePrevious ? "重新开始编号" : "继续前一列表"}
          </button>}
          <div className="list-footer">
            {simple(0)}
            <button
              type="button"
              role="menuitemcheckbox"
              aria-checked={auto}
              aria-label="自动编号列表"
              onClick={() => {
                changeAutoNumbering(!auto);
                setAuto(!auto);
              }}
            >
              <span>{auto ? "☑" : "☐"}</span> 自动编号列表
            </button>
          </div>
        </>
      )}
      <button
        className="list-custom"
        aria-label={bullet ? "自定义项目符号" : "自定义编号"}
        type="button"
        role="menuitem"
        onClick={custom}
      >
        {bullet ? "自定义项目符号" : "自定义编号"}
      </button>
    </div>
  );
}

function valid(level: ListLevel, i: number) {
  return (
    !(level.format === "bullet" && !level.pattern.trim()) &&
    !/[\p{Cc}\ufffe\uffff]/u.test(level.pattern) &&
    ![...level.pattern.matchAll(/%([0-9])/g)].some(
      (m) => level.format === "bullet" || m[1] === "0" || Number(m[1]) > i + 1,
    )
  );
}
function singleTemplate(l: ListLevel) {
  return Array.from({ length: 9 }, (_, i) => ({
    ...l,
    pattern: l.pattern.replaceAll("%1", "%" + (i + 1)),
    indent: Math.min(18000, l.indent + i * 335),
    textIndent: Math.min(18000, l.textIndent + i * 335),
    ...(l.tab != null ? { tab: Math.min(18000, l.tab + i * 335) } : {}),
  }));
}
function Measure({
  label,
  value,
  update,
}: {
  label: string;
  value: number;
  update: (v: number) => void;
}) {
  const [unit, setUnit] = useState("厘米");
  const scale = unit === "厘米" ? 1440 / 2.54 : unit === "磅" ? 20 : 1440;
  return (
    <label>
      {label}
      <span className="list-measure">
        <input
          type="number"
          min="0"
          step="any"
          max={18000 / scale}
          key={unit + "-" + label}
          aria-label={label}
          defaultValue={Number((value / scale).toFixed(2))}
          onChange={(e) => {
            if (e.target.value !== "")
              update(
                Math.max(
                  0,
                  Math.min(18000, Math.round(Number(e.target.value) * scale)),
                ),
              );
          }}
          required
        />
        <select
          aria-label={label + "单位"}
          value={unit}
          onChange={(e) => setUnit(e.target.value)}
        >
          {["厘米", "磅", "英寸"].map((u) => (
            <option key={u}>{u}</option>
          ))}
        </select>
      </span>
    </label>
  );
}
export function ListSettings({
  kind,
  current,
  apply,
  close,
}: Props & { close: () => void }) {
  const bullet = kind === "bullet",
    title = bullet ? "自定义符号列表" : "自定义编号列表";
  const dialog = useRef<HTMLDialogElement>(null);
  const initial = current?.kind === kind ? current.levels : undefined;
  const [multi, setMulti] = useState(!!initial);
  const [depth, setDepth] = useState(initial ? current!.level : 0);
  const [rows, setRows] = useState(
    initial ?? (bullet ? symbolLists : numberedLists)[0].levels,
  );
  const [single, setSingle] = useState(
    initial?.[0] ??
      definition(bullet ? "bullet" : "decimal", bullet ? "●" : "%1.", 0),
  );
  const levels = multi ? rows : singleTemplate(single);
  const l = levels[depth];
  const patch = (p: Partial<ListLevel>) => {
    if (!multi) setSingle({ ...single, ...p });
    else setRows(rows.map((r, i) => (i === depth ? { ...r, ...p } : r)));
  };
  const ok = levels.every(valid);
  const preview = ok
    ? projectListLabels(levels, multi ? [0, 1, 2, 3, 4, 5, 6, 7, 8] : [0, 0, 0])
    : undefined;
  useLayoutEffect(() => {
    const el = dialog.current!;
    el.showModal();
    return () => el.close();
  }, []);
  function flag(label: string, key: "bold" | "italic" | "legal") {
    return (
      <label>
        <input
          type="checkbox"
          aria-label={label}
          checked={l[key]}
          onChange={(e) => patch({ [key]: e.target.checked })}
        />
        {label}
      </label>
    );
  }
  function field(label: string, child: ReactNode) {
    return (
      <label>
        {label}
        {child}
      </label>
    );
  }
  return (
    <Portal>
      <dialog
        ref={dialog}
        className="list-settings"
        aria-label={title}
        onCancel={(e) => {
          e.preventDefault();
          close();
        }}
        onKeyDown={(e) => e.stopPropagation()}
      >
        <form
          onSubmit={(e) => {
            e.preventDefault();
            if (ok) {
              apply({ type: "list", kind, levels });
            }
          }}
        >
          <header>
            <strong>{title}</strong>
            <div>
              {["单级", "多级"].map((name, i) => (
                <button
                  key={name}
                  type="button"
                  aria-pressed={multi === !!i}
                  onClick={() => {
                    setMulti(!!i);
                    setDepth(0);
                  }}
                >
                  {name}
                </button>
              ))}
            </div>
          </header>
          {multi && (
            <nav>
              级别{" "}
              {rows.map((_, i) => (
                <button
                  type="button"
                  key={i}
                  aria-pressed={i === depth}
                  aria-label={"第" + (i + 1) + "级"}
                  onClick={() => setDepth(i)}
                >
                  {i + 1}
                </button>
              ))}
            </nav>
          )}
          <div className="list-config">
            <div className="list-fields" key={String(multi) + depth}>
              {!bullet && (
                <div className="list-pair">
                  {field(
                    "编号样式",
                    <select
                      aria-label="编号样式"
                      value={l.format}
                      onChange={(e) => {
                        const format = e.target.value as ListLevel["format"];
                        patch({
                          format,
                          pattern:
                            format === "bullet"
                              ? "●"
                              : format === "none"
                                ? ""
                                : format === "decimalEnclosedCircle"
                                  ? "%" + (depth + 1)
                                  : l.pattern.includes("%")
                                    ? l.pattern
                                    : "%" + (depth + 1) + ".",
                        });
                      }}
                    >
                      {Object.entries(formats).map(([k, v]) => (
                        <option value={k} key={k}>
                          {v}
                        </option>
                      ))}
                    </select>,
                  )}
                  {field(
                    "起始编号",
                    <input
                      type="number"
                      aria-label="起始编号"
                      required
                      min={0}
                      max={32767}
                      defaultValue={l.start}
                      onChange={(e) =>
                        patch({
                          start: Math.max(
                            0,
                            Math.min(32767, Math.floor(Number(e.target.value))),
                          ),
                        })
                      }
                    />,
                  )}
                </div>
              )}
              {l.format === "bullet" && (
                <div className="list-glyphs">
                  {glyphs.map((g) => (
                    <button
                      type="button"
                      key={g}
                      aria-label={"使用符号 " + g}
                      aria-pressed={l.pattern === g}
                      onClick={() => patch({ pattern: g })}
                    >
                      {g}
                    </button>
                  ))}
                </div>
              )}
              <label>
                {l.format === "bullet" ? "项目符号字符" : "输入编号的格式"}
                <input
                  maxLength={64}
                  aria-label="标记格式"
                  value={l.pattern}
                  onChange={(e) => patch({ pattern: e.target.value })}
                />
              </label>
              {!bullet && l.format !== "bullet" && (
                <small>
                  用 %{depth + 1} 表示本级编号
                  {depth > 0 ? "，%1 表示第一级编号" : ""}。
                </small>
              )}
              {multi && !bullet && l.format !== "bullet" && (
                <div className="list-inline">
                  {flag("正规形式编号", "legal")}
                  {depth > 0 && (
                    <select
                      value=""
                      aria-label="包含的级别编号来自"
                      onChange={(e) => {
                        if (e.target.value)
                          patch({
                            pattern: (
                              "%" +
                              e.target.value +
                              "." +
                              l.pattern
                            ).slice(0, 64),
                          });
                      }}
                    >
                      <option value="">插入上级编号</option>
                      {rows.slice(0, depth).map((_, i) => (
                        <option key={i} value={i + 1}>
                          第 {i + 1} 级
                        </option>
                      ))}
                    </select>
                  )}
                </div>
              )}
              {!ok && (
                <small role="alert">
                  请检查各级标记，编号只能引用本级或上级，项目符号不能为空。
                </small>
              )}
              <div className="list-pair">
                <Measure
                  label="编号位置"
                  value={l.indent}
                  update={(indent) => patch({ indent })}
                />
                {field(
                  "对齐位置",
                  <select
                    aria-label="对齐位置"
                    value={l.align}
                    onChange={(e) =>
                      patch({ align: e.target.value as ListLevel["align"] })
                    }
                  >
                    <option value="left">左对齐</option>
                    <option value="center">居中</option>
                    <option value="right">右对齐</option>
                  </select>,
                )}
                <Measure
                  label="文本缩进位置"
                  value={l.textIndent}
                  update={(textIndent) => patch({ textIndent })}
                />
                {field(
                  "编号之后",
                  <select
                    value={l.suffix}
                    aria-label="编号之后"
                    onChange={(e) =>
                      patch({
                        suffix: e.target.value as ListLevel["suffix"],
                        tab: undefined,
                      })
                    }
                  >
                    <option value="tab">制表符</option>
                    <option value="space">空格</option>
                    <option value="nothing">无</option>
                  </select>,
                )}
              </div>
              {l.suffix === "tab" && (
                <div className="list-inline">
                  <label>
                    <input
                      type="checkbox"
                      checked={l.tab != null}
                      onChange={(e) =>
                        patch({
                          tab: e.target.checked ? l.textIndent : undefined,
                        })
                      }
                    />
                    制表位添加位置
                  </label>
                  {l.tab != null && (
                    <Measure
                      label="制表位"
                      value={l.tab}
                      update={(tab) => patch({ tab })}
                    />
                  )}
                </div>
              )}
              <div className="list-pair">
                {field(
                  "字体",
                  <select
                    value={l.font ?? ""}
                    aria-label="标记字体"
                    onChange={(e) =>
                      patch({ font: e.target.value || undefined })
                    }
                  >
                    <option value="">跟随正文</option>
                    {Array.from(
                      new Set([
                        "微软雅黑",
                        "宋体",
                        "黑体",
                        "楷体",
                        "Arial",
                        "Times New Roman",
                        ...(l.font ? [l.font] : []),
                      ]),
                    ).map((f) => (
                      <option key={f}>{f}</option>
                    ))}
                  </select>,
                )}
                {field(
                  "字号（磅）",
                  <input
                    aria-label="标记字号"
                    placeholder="跟随正文"
                    type="number"
                    min="6"
                    max="96"
                    defaultValue={l.sizePt ?? ""}
                    onChange={(e) =>
                      patch({
                        sizePt: e.target.value
                          ? Math.min(
                              96,
                              Math.max(6, Math.round(Number(e.target.value))),
                            )
                          : undefined,
                      })
                    }
                  />,
                )}
              </div>
              <div className="list-inline">
                {flag("加粗", "bold")}
                {flag("倾斜", "italic")}
                <input
                  type="color"
                  aria-label="标记颜色"
                  value={l.color ?? "#222222"}
                  onChange={(e) => patch({ color: e.target.value })}
                />
                <button
                  type="button"
                  onClick={() => patch({ color: undefined })}
                >
                  自动颜色
                </button>
              </div>
            </div>
            <section aria-label="列表预览">
              <strong>预览</strong>
              {preview?.map((text, i) => {
                const def = levels[multi ? i : 0];
                return (
                  <div
                    key={i}
                    data-active={multi && i === depth}
                    style={{ paddingLeft: Math.min(144, def.indent / 15) }}
                  >
                    <span style={markerStyle(def)}>{text}</span>
                    <i />
                  </div>
                );
              })}
            </section>
          </div>
          <footer>
            <button type="button" onClick={close}>
              取消
            </button>
            <button type="submit" disabled={!ok}>
              确定
            </button>
          </footer>
        </form>
      </dialog>
    </Portal>
  );
}
