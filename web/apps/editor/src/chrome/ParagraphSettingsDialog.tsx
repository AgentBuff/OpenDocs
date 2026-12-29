import { TabStopsPanel } from "./TabStopsPanel.js";
import {
  lineTextAlignments,
  parseLineTextAlignment,
  type LineTextAlignment,
} from "@open-office/schema/artifact";
import { Button, Icon, Portal, Select } from "@open-office/ui";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type {
  BlockPresentation,
  LineHeight,
} from "@open-office/schema/artifact";
import {
  alignTextRuns,
  spaceMixedText,
  mixedSpacing,
  lineHeightCss,
  lineHeightLabel,
  paragraphLayout,
  nominalGapPx,
  paragraphGapCss,
} from "../blocks/paragraphLayout.js";

export const LINE_HEIGHT_PRESETS = [
  1, 1.15, 1.3, 1.5, 1.75, 2, 2.5, 3,
] as const;

export type ParagraphSettingsValue = Omit<
  BlockPresentation,
  "indentStart" | "indentEnd" | "list" | "namedStyle"
> & {
  indentLevel: number;
  indentRight: number;
};

interface ParagraphSettingsDialogProps {
  open: boolean;
  characterPt?: number;
  mixedTabs?: boolean;
  defaultTabStopTwips?: number;
  value: ParagraphSettingsValue;
  onClose: () => void;
  onApply: (
    value: ParagraphSettingsValue,
    changed: Partial<ParagraphSettingsValue>,
    defaultTabStopTwips?: number,
  ) => void;
}

const tabs = ["缩进和间距", "换行和分页", "中文版式"] as const;
const lineModes = {
  "1": "单倍行距",
  "1.5": "1.5 倍行距",
  "2": "2 倍行距",
  atLeast: "最小值",
  exact: "固定值",
  multiple: "多倍行距",
};
type Mode = keyof typeof lineModes;
const initialMode = (h: LineHeight): Mode =>
  typeof h === "object"
    ? h.rule
    : [1, 1.5, 2].includes(h)
      ? (String(h) as Mode)
      : "multiple";
const ptPerUnit = {
  磅: 1,
  英寸: 72,
  厘米: 72 / 2.54,
  毫米: 72 / 25.4,
  字符: 12,
  px: 0.75,
  行: 12,
  自动: 1,
};
type Unit = keyof typeof ptPerUnit;
type Field =
  | "spacingBefore"
  | "spacingAfter"
  | "indentLevel"
  | "indentRight"
  | "firstLineIndent"
  | "hangingIndent"
  | "lineHeight";
const labelNames: Record<Field, string> = {
  indentLevel: "左侧",
  indentRight: "右侧",
  firstLineIndent: "首行",
  hangingIndent: "悬挂",
  spacingBefore: "段前",
  spacingAfter: "段后",
  lineHeight: "设置值",
};
const defaults = {
  indentLevel: "字符",
  indentRight: "字符",
  firstLineIndent: "字符",
  hangingIndent: "字符",
  spacingBefore: "磅",
  spacingAfter: "磅",
  lineHeight: "磅",
} as const;
const pagination = {
  widowControl: "孤行控制",
  keepNext: "与下段同页",
  keepLines: "段中不分页",
  pageBreakBefore: "段前分页",
};
const chinese = {
  kinsoku: "按中文习惯控制首尾字符",
  wrapLatin: "允许西文在单词中间换行",
  autoSpaceLatin: "自动调整中文与西文的间距",
  autoSpaceDigits: "自动调整中文与数字的间距",
  wordBreak: "中文断行",
};
type Switch =
  keyof typeof pagination | keyof typeof chinese | "contextualSpacing" | "snapToGrid";

function rounded(n: number) {
  return Number(n.toFixed(5));
}
function unitPoints(field: Field, unit: Unit, characterPt: number) {
  return unit === "字符" && (field === "indentLevel" || field === "indentRight")
    ? characterPt
    : ptPerUnit[unit];
}
function pointScale(field: Field) {
  if (field === "spacingBefore" || field === "spacingAfter") return 0.75;
  if (field === "lineHeight") return 1 / 20;
  if (field === "indentLevel" || field === "indentRight") return 18;
  return 12;
}

const alignmentLabels: Record<LineTextAlignment, string> = {
  top: "顶端",
  center: "居中",
  baseline: "基线",
  bottom: "底部",
  auto: "自动",
};

function SampleText({
  draft,
  mixedSizes,
}: {
  draft: ParagraphSettingsValue;
  mixedSizes: boolean;
}) {
  const ref = useRef<HTMLSpanElement>(null);
  const mode = mixedSpacing(draft);
  useLayoutEffect(() => {
    const fragment = document.createDocumentFragment();
    if (mixedSizes) {
      for (const [text, size] of [
        ["项目A", 26],
        ["　完成率", 14],
        ["86", 28],
        ["%", 15],
      ] as const) {
        const run = document.createElement("span");
        run.dataset.runStart = String(fragment.childElementCount);
        run.style.fontSize = size + "px";
        run.textContent = text;
        fragment.append(run);
      }
      alignTextRuns(fragment, draft.textAlignment);
    } else {
      fragment.append(
        "文档协作与排版实践　项目计划第3版。选择行距和段落间距，观察文字与下一段之间的距离。用AgentBuff Office排版中英文。",
      );
    }
    spaceMixedText(fragment, mode);
    ref.current?.replaceChildren(fragment);
  }, [mode, mixedSizes, draft.textAlignment]);
  return <span ref={ref} />;
}

export function ParagraphSettingsDialog({
  open,
  characterPt = 11,
  defaultTabStopTwips, mixedTabs,
  value,
  onClose,
  onApply,
}: ParagraphSettingsDialogProps) {
  const [draft, setDraft] = useState(value);
  const [mode, setMode] = useState<Mode>(initialMode(value.lineHeight));
  const [units, setUnits] = useState<Record<Field, Unit>>(defaults);
  const [raw, setRaw] = useState<Partial<Record<Field, string>>>({});
  const [showStops, setShowStops] = useState(false);
  const [tab, setTab] = useState(0);
  const priorGaps = useRef({ spacingBefore: 0, spacingAfter: 0 });
  const touched = useRef(new Set<keyof ParagraphSettingsValue>());
  const panel = useRef<HTMLElement>(null);
  useEffect(() => {
    if (!open) return;
    setDraft(value);
    setMode(initialMode(value.lineHeight));
    const initial: Record<Field, Unit> = { ...defaults };
    for (const field of ["spacingBefore", "spacingAfter"] as const) {
      const gap = value[field];
      priorGaps.current[field] = gap === "auto" ? 0 : nominalGapPx(gap);
      if (typeof gap !== "number")
        initial[field] = gap === "auto" ? "自动" : "行";
    }
    setUnits(initial);
    setRaw({});
    touched.current.clear();
    setShowStops(false);
    setTab(0);
    panel.current?.focus({ preventScroll: true });
  }, [open, value]);
  if (!open) return null;
  function submit(stops?: BlockPresentation["tabStops"], interval?: number) {
    const changed = Object.fromEntries(Array.from(touched.current, key => [key, draft[key]]));
    if (stops) changed.tabStops = stops;
    if (Object.keys(changed).length || interval !== undefined) onApply(draft, changed, interval);
    onClose();
  }
  const update = <K extends keyof ParagraphSettingsValue>(
    key: K,
    v: ParagraphSettingsValue[K],
  ) => {
    touched.current.add(key);
    setDraft((current) => ({ ...current, [key]: v }));
  };
  const changeMode = (m: Mode) => {
    setMode(m);
    setRaw((old) => ({ ...old, lineHeight: undefined }));
    const h = draft.lineHeight;
    if (m === "exact" || m === "atLeast")
      update("lineHeight", {
        rule: m,
        twips: typeof h === "object" ? h.twips : 240,
      });
    else
      update(
        "lineHeight",
        m === "multiple" ? (typeof h === "number" ? h : 1) : Number(m),
      );
  };
  const multiple = typeof draft.lineHeight === "number";
  function converted(field: Field, text: string) {
    if (!text.trim() || !Number.isFinite(Number(text))) return;
    const num = Number(text);
    if (field === "lineHeight" && multiple)
      return num >= 0.1 && num <= 10 ? num : undefined;
    const v =
      (num * unitPoints(field, units[field], characterPt)) / pointScale(field);
    if (field === "lineHeight")
      return v >= 1 && v <= 31680 ? Math.round(v) : undefined;
    if (field === "indentLevel" || field === "indentRight")
      return v >= -20 && v <= (field === "indentLevel" ? 20 : 1000)
        ? v
        : undefined;
    return v >= 0 && v <= 1000 ? v : undefined;
  }
  const invalid = (Object.keys(raw) as Field[]).filter(
    (field) =>
      raw[field] !== undefined && converted(field, raw[field]!) === undefined,
  );
  function measurement(field: Field) {
    const label = labelNames[field],
      line = field === "lineHeight",
      factor = line && multiple;
    const gap = field === "spacingBefore" || field === "spacingAfter";
    const side = field === "indentLevel" || field === "indentRight";
    const v = draft[field];
    const n =
      typeof v === "number"
        ? v
        : v === "auto"
          ? 0
          : "twips" in v
            ? v.twips
            : nominalGapPx(v);
    const ratio = factor
      ? 1
      : pointScale(field) / unitPoints(field, units[field], characterPt);
    const displayed = raw[field] ?? String(rounded(n * ratio));
    const fixedMode = factor && mode !== "multiple";
    const available = gap
      ? ["磅", "英寸", "厘米", "毫米", "行", "自动", "px"]
      : (Object.keys(ptPerUnit) as Unit[]).filter(
          (u) => u !== "行" && u !== "自动" && (!line || u !== "px"),
        );
    return (
      <div className="paragraph-settings__measure">
        <label>
          <span>{label}</span>
          <input
            type="number"
            min={side ? undefined : factor ? 0.1 : 0}
            step={
              factor
                ? 0.1
                : units[field] === "行"
                  ? 0.25
                  : side && ["字符", "磅"].includes(units[field])
                    ? 0.5
                    : 0.05
            }
            disabled={units[field] === "自动"}
            aria-label={label}
            value={displayed}
            readOnly={fixedMode}
            aria-invalid={invalid.includes(field)}
            onChange={(event) => {
              const text = event.target.value;
              setRaw((old) => ({ ...old, [field]: text }));
              const parsed = converted(field, text);
              if (parsed === undefined) return;
              if (line && typeof draft.lineHeight === "object")
                update("lineHeight", { ...draft.lineHeight, twips: parsed });
              else if (gap && units[field] === "行")
                update(field, {
                  lineHundredths: Math.round(Number(text) * 100),
                });
              else {
                update(field, parsed);
                if (
                  parsed > 0 &&
                  (field === "firstLineIndent" || field === "hangingIndent")
                ) {
                  const other =
                    field === "firstLineIndent"
                      ? "hangingIndent"
                      : "firstLineIndent";
                  update(other, 0);
                  setRaw((old) => ({ ...old, [other]: undefined }));
                }
              }
            }}
          />
        </label>
        {factor ? (
          <span>倍</span>
        ) : (
          <select
            aria-label={label + "单位"}
            value={units[field]}
            disabled={invalid.includes(field)}
            onChange={(event) => {
              const unit = event.target.value as Unit;
              if (gap) {
                const current = draft[field];
                const pixels =
                  current === "auto"
                    ? priorGaps.current[field]
                    : nominalGapPx(current);
                if (unit === "自动") {
                  priorGaps.current[field] = pixels;
                  update(field, "auto");
                } else if (unit === "行") {
                  update(field, {
                    lineHundredths: Math.round((pixels * 100) / 16),
                  });
                } else if (typeof current !== "number") {
                  update(field, pixels);
                }
              }
              setUnits((old) => ({ ...old, [field]: unit }));
              setRaw((old) => ({ ...old, [field]: undefined }));
            }}
          >
            {available.map((u) => (
              <option key={u}>{u}</option>
            ))}
          </select>
        )}
      </div>
    );
  }
  function toggle(key: Switch, label: string) {
    const checked =
      draft[key] ??
      ["snapToGrid", "kinsoku", "autoSpaceLatin", "autoSpaceDigits"].includes(key);
    return (
      <label key={key} className="paragraph-settings__check">
        <input
          type="checkbox"
          aria-label={label}
          checked={checked}
          onChange={(event) => update(key, event.target.checked)}
        />
        <span>{label}</span>
      </label>
    );
  }
  const error = invalid[0];
  const message =
    error === "lineHeight"
      ? multiple
        ? "行距为 0.1 到 10 倍"
        : "行距为 0.05 到 1584 磅，按 0.05 磅取整"
      : error === "indentLevel" || error === "indentRight"
        ? labelNames[error] +
          "缩进超出范围，请输入 −480 到 " +
          (error === "indentLevel" ? "480" : "24000") +
          " px 对应的值"
        : error && units[error] === "行"
          ? "段落间距为 0 至 62.5 行"
          : error
            ? labelNames[error] +
              "超出范围，请输入 0 到 1000 之间的值（按原单位）"
            : "";
  return (
    <Portal>
      <div
        className="paragraph-settings__scrim"
        role="presentation"
        onMouseDown={(e) => {
          if (e.target === e.currentTarget) onClose();
        }}
      >
        <section
          className="paragraph-settings"
          ref={panel}
          tabIndex={-1}
          role="dialog"
          aria-modal="true"
          aria-labelledby="paragraph-settings-title"
          onKeyDown={(event) => {
            if (event.key === "Escape" && !event.defaultPrevented) {
              event.stopPropagation();
              onClose();
            }
            if (event.key === "Tab") {
              const list = panel.current?.querySelectorAll<HTMLElement>(
                'button:enabled,input:enabled,select:enabled,[tabindex="0"]',
              );
              if (!list?.length) return;
              const first = list[0],
                last = list[list.length - 1];
              if (
                event.shiftKey &&
                (event.target === first || event.target === panel.current)
              ) {
                event.preventDefault();
                last.focus();
              } else if (!event.shiftKey && event.target === last) {
                event.preventDefault();
                first.focus();
              }
            }
          }}
        >
          <header className="paragraph-settings__header">
            <h2 id="paragraph-settings-title">{showStops ? "制表位" : "段落"}</h2>
            <button
              type="button"
              className="paragraph-settings__close"
              aria-label={showStops ? "关闭制表位" : "关闭段落设置"}
              onClick={onClose}
            >
              <Icon name="close" />
            </button>
          </header>
          {showStops ? <TabStopsPanel initial={draft.tabStops} interval={defaultTabStopTwips} character={characterPt}
            mixed={mixedTabs} cancel={onClose} apply={submit} /> : <>
          <div
            className="paragraph-settings__tabs"
            role="tablist"
            aria-label="段落设置分类"
          >
            {tabs.map((text, i) => (
              <button
                key={text}
                type="button"
                role="tab"
                aria-selected={tab === i}
                onClick={() => setTab(i)}
              >
                {text}
              </button>
            ))}
          </div>
          <div className="paragraph-settings__body">
            {tab === 0 ? (
              <>
                <fieldset>
                  <legend>常规</legend>
                  <div className="paragraph-settings__grid">
                    <label>
                      <span>对齐方式</span>
                      <Select
                        aria-label="对齐方式"
                        value={
                          draft.align === "justify" && draft.wordBreak
                            ? "distribute"
                            : draft.align
                        }
                        onChange={(e) => {
                          const value = e.target.value;
                          update(
                            "align",
                            value === "distribute"
                              ? "justify"
                              : (value as BlockPresentation["align"]),
                          );
                          update("wordBreak", value === "distribute");
                        }}
                      >
                        <option value="left">左对齐</option>
                        <option value="center">居中对齐</option>
                        <option value="right">右对齐</option>
                        <option value="justify">两端对齐</option>
                        <option value="distribute">分散对齐</option>
                      </Select>
                    </label>
                    <label>
                      <span>大纲级别</span>
                      <select
                        aria-label="大纲级别"
                        value={draft.outlineLevel ?? ""}
                        onChange={(e) =>
                          update("outlineLevel", Number(e.target.value))
                        }
                      >
                        {draft.outlineLevel === undefined && (
                          <option value="" disabled>
                            多种级别
                          </option>
                        )}
                        <option value={0}>正文文本</option>
                        {Array.from({ length: 9 }, (_, i) => (
                          <option key={i + 1} value={i + 1}>
                            {i + 1}级
                          </option>
                        ))}
                      </select>
                    </label>
                  </div>
                </fieldset>
                <fieldset>
                  <legend>缩进</legend>
                  <div className="paragraph-settings__grid">
                    {measurement("indentLevel")}
                    {measurement("indentRight")}
                    <label>
                      <span>特殊格式</span>
                      <select
                        aria-label="特殊格式"
                        value={
                          draft.firstLineIndent > 0
                            ? "first"
                            : draft.hangingIndent > 0
                              ? "hanging"
                              : "none"
                        }
                        onChange={(e) => {
                          update(
                            "firstLineIndent",
                            e.target.value === "first"
                              ? draft.firstLineIndent || 2
                              : 0,
                          );
                          update(
                            "hangingIndent",
                            e.target.value === "hanging"
                              ? draft.hangingIndent || 2
                              : 0,
                          );
                          setRaw((old) => ({
                            ...old,
                            firstLineIndent: undefined,
                            hangingIndent: undefined,
                          }));
                        }}
                      >
                        <option value="none">无</option>
                        <option value="first">首行缩进</option>
                        <option value="hanging">悬挂缩进</option>
                      </select>
                    </label>
                    <span className="paragraph-settings__hint">
                      首行与悬挂缩进只能选一种。
                    </span>
                    {measurement("firstLineIndent")}
                    {measurement("hangingIndent")}
                  </div>
                </fieldset>
                <fieldset>
                  <legend>间距</legend>
                  <div className="paragraph-settings__grid">
                    {measurement("spacingBefore")}
                    {measurement("spacingAfter")}
                    <label>
                      <span>行距</span>
                      <select
                        aria-label="行距"
                        value={mode}
                        onChange={(e) => changeMode(e.target.value as Mode)}
                      >
                        {(
                          [
                            "1",
                            "1.5",
                            "2",
                            "atLeast",
                            "exact",
                            "multiple",
                          ] as const
                        ).map((m) => (
                          <option key={m} value={m}>
                            {lineModes[m]}
                          </option>
                        ))}
                      </select>
                    </label>
                    {measurement("lineHeight")}
                  </div>
                </fieldset>
                {toggle("contextualSpacing", "不要在相同样式的段落间增加间距")}
                {toggle("snapToGrid", "在定义文档网格时对齐网格")}
              </>
            ) : (
              <fieldset>
                <legend>{tab === 1 ? "分页" : "中文版式"}</legend>
                <div className="paragraph-settings__checklist">
                  {Object.entries(tab === 1 ? pagination : chinese).map(
                    ([k, label]) => toggle(k as Switch, label),
                  )}
                </div>
                {tab === 2 && (
                  <label className="paragraph-settings__alignment">
                    文本对齐方式
                    <select
                      aria-label="文本对齐方式"
                      value={draft.textAlignment ?? ""}
                      onChange={(event) =>
                        update(
                          "textAlignment",
                          parseLineTextAlignment(event.target.value),
                        )
                      }
                    >
                      {draft.textAlignment === undefined && (
                        <option disabled value="">
                          多种对齐方式
                        </option>
                      )}
                      {lineTextAlignments.map((mode) => (
                        <option key={mode} value={mode}>
                          {alignmentLabels[mode]}
                        </option>
                      ))}
                    </select>
                  </label>
                )}
              </fieldset>
            )}
            <fieldset>
              <legend>预览　{lineHeightLabel(draft.lineHeight)}</legend>
              <div className="paragraph-settings__preview">
                <div>上一段　项目背景与目标</div>
                <div
                  data-preview-paragraph
                  style={{
                    ...paragraphLayout(draft),
                    textAlign: draft.align,
                    textAlignLast:
                      draft.align === "justify" && draft.wordBreak
                        ? "justify"
                        : undefined,
                    textIndent:
                      draft.firstLineIndent - draft.hangingIndent + "em",
                    marginLeft: draft.indentLevel * 24,
                    marginRight: draft.indentRight * 24,
                    lineHeight: lineHeightCss(draft.lineHeight),
                    paddingTop: draft.contextualSpacing
                      ? 0
                      : paragraphGapCss(draft.spacingBefore),
                    paddingBottom: draft.contextualSpacing
                      ? 0
                      : paragraphGapCss(draft.spacingAfter),
                    ...(draft.wordBreak
                      ? { wordBreak: "break-all", lineBreak: "anywhere" }
                      : {}),
                  }}
                >
                  <SampleText draft={draft} mixedSizes={tab === 2} />
                </div>
                <div>下一段　时间安排</div>
              </div>
            </fieldset>
          </div>
          <footer className="paragraph-settings__footer">
            <Button className="tab-stops__start" disabled={!!error} onClick={() => { setShowStops(true); panel.current?.focus(); }}>制表位</Button>
            {error && <span role="alert">{message}</span>}
            <Button onClick={onClose}>取消</Button>
            <Button
              variant="primary"
              disabled={!!error}
              onClick={() => submit()}
            >
              确定
            </Button>
          </footer>
          </>}
        </section>
      </div>
    </Portal>
  );
}
