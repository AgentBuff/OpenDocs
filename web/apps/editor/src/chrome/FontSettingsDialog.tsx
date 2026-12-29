import { Button, Icon, Input, Popover, Portal } from "@open-office/ui";
import {
  isUnderlineStyle,
  type InlineStylePatch,
} from "@open-office/schema/artifact";
import { ColorPalette } from "./ColorPalette.js";
import {
  capsCss,
  secondWaveCss,
  dialogUnderlineOptions,
  underlineCss,
} from "../blocks/characterStyles.js";
import { useState } from "react";
import { FontPicker } from "../typography/FontPicker.js";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";
import {
  bodyFontSizePt,
  documentSizeOptions,
  sizeLabel,
  sizePoints,
} from "../typography/documentSizes.js";
import { spacingModes, spacingUnits, useFontMetrics } from "./fontMetrics.js";
import "./font-settings.css";

/** Drafts contain only changed attributes; mixed selections keep their other marks. */
export function FontSettingsDialog({
  value,
  recent,
  onClose,
  onApply,
}: {
  value: ToolbarSelectionState;
  recent: readonly string[];
  onClose: () => void;
  onApply: (patch: Record<string, unknown | null>) => void;
}) {
  const [patch, setPatch] = useState<InlineStylePatch>({});
  const [advanced, setAdvanced] = useState(false);
  const metrics = useFontMetrics(value);
  const [westernLoading, setWesternLoading] = useState(false);
  const [fontLoading, setFontLoading] = useState(false);
  const [size, setSize] = useState(
    value.fontSize === null ? "" : String(value.fontSize),
  );
  const update = <K extends keyof InlineStylePatch>(
    key: K,
    next: InlineStylePatch[K],
  ) => setPatch((current) => ({ ...current, [key]: next }));
  const validSize =
    size === "" ||
    (Number.isFinite(Number(size)) && Number(size) > 0 && Number(size) <= 512);
  const applySize = (input: string) => {
    setSize(input);
    update("fontSize", input ? Number(input) : null);
  };
  const label = sizeLabel(size && validSize ? Number(size) : null);
  const custom =
    size !== "" &&
    !documentSizeOptions.some((option) => option.value === label);
  const font =
    patch.fontFamily === undefined ? value.fontFamily : patch.fontFamily;
  const western =
    patch.westernFontFamily === undefined
      ? value.westernFontFamily
      : patch.westernFontFamily;
  const color = patch.color === undefined ? value.color : patch.color;
  const script =
    patch.verticalAlign === undefined
      ? value.verticalAlign
      : patch.verticalAlign;
  const line =
    (patch.underlineStyle === undefined
      ? value.underlineStyle
      : patch.underlineStyle) ?? "solid";
  const mark = (key: keyof typeof value.marks) =>
    patch[key] === undefined ? value.marks[key] : Boolean(patch[key]);
  const underlined = mark("underline");
  const mixed = value.partialEffects;
  const indeterminate =
    (partial?: boolean) => (input: HTMLInputElement | null) => {
      if (input) input.indeterminate = !!partial;
    };
  const mixedLine =
    patch.underline === undefined &&
    (mixed?.underline ||
      (underlined && value.underlineStyle === null && value.hasTextSelection));
  const mixedInk =
    patch.underlineColor === undefined && value.mixedUnderlineColor;
  const [paletteOpen, setPaletteOpen] = useState(false);
  const ink =
    patch.underlineColor === undefined
      ? value.underlineColor
      : patch.underlineColor;
  const decoration = underlined ? underlineCss(line, ink) : {};
  const caps = patch.fontCaps === undefined ? value.fontCaps : patch.fontCaps;
  const strike = mark("strikethrough");
  const double =
    patch.doubleStrike === undefined ? value.doubleStrike : patch.doubleStrike;
  const mixedFace =
    (mixed?.bold && patch.bold === undefined) ||
    (mixed?.italic && patch.italic === undefined);
  const face = mixedFace
    ? ""
    : String(Number(mark("bold")) + 2 * Number(mark("italic")));
  const previewText = western ? (
    <>
      项目进度
      <span style={{ fontFamily: western }}> AgentBuff 86%</span>
    </>
  ) : (
    "项目进度 AgentBuff 86%"
  );
  const wave =
    underlined && line === "doubleWavy" ? (
      <span style={secondWaveCss(ink)}>{previewText}</span>
    ) : (
      previewText
    );
  return (
    <Portal>
      <div
        className="paragraph-settings__scrim"
        role="presentation"
        onMouseDown={(event) => {
          if (event.target === event.currentTarget) onClose();
        }}
      >
        <section
          className="paragraph-settings font-settings"
          role="dialog"
          aria-modal="true"
          aria-labelledby="font-settings-title"
          onKeyDown={(event) => {
            if (event.key === "Escape" && !paletteOpen) {
              event.stopPropagation();
              onClose();
            }
          }}
        >
          <header className="paragraph-settings__header">
            <h2 id="font-settings-title">字体设置</h2>
            <button
              type="button"
              className="paragraph-settings__close"
              aria-label="关闭字体设置"
              onClick={onClose}
            >
              <Icon name="close" />
            </button>
          </header>
          <div
            role="tablist"
            aria-label="字体设置"
            className="paragraph-settings__tabs"
          >
            {["字体", "高级"].map((name, index) => (
              <button
                type="button"
                role="tab"
                key={name}
                aria-label={index ? "高级" : "字体选项"}
                aria-selected={advanced === Boolean(index)}
                onClick={() => setAdvanced(Boolean(index))}
              >
                {name}
              </button>
            ))}
          </div>
          <div className="paragraph-settings__body">
            <div hidden={advanced} className="font-settings__basic">
              <fieldset>
                <legend>字体</legend>
                <div className="font-settings__sizes font-settings__families">
                  <div>
                    <span>中文字体</span>
                    <FontPicker
                      name="中文字体"
                      onLoadingChange={setFontLoading}
                      popupClassName="font-settings-popup"
                      value={font ?? ""}
                      onChange={(next) => update("fontFamily", next || null)}
                    />
                  </div>
                  <div>
                    <span>西文字体</span>
                    <FontPicker
                      western
                      name="西文字体"
                      onLoadingChange={setWesternLoading}
                      mixed={
                        value.mixedWesternFont &&
                        patch.westernFontFamily === undefined
                      }
                      popupClassName="font-settings-popup"
                      value={western ?? ""}
                      onChange={(next) =>
                        update("westernFontFamily", next || null)
                      }
                    />
                  </div>
                </div>
                <div className="font-settings__sizes font-settings__face">
                  <label>
                    <span>字形</span>
                    <select
                      aria-label="字形"
                      value={face}
                      onChange={(event) => {
                        const flags = Number(event.target.value);
                        setPatch((current) => ({
                          ...current,
                          bold: !!(flags & 1),
                          italic: !!(flags & 2),
                        }));
                      }}
                    >
                      {mixedFace && (
                        <option value="" disabled>
                          多种字形
                        </option>
                      )}
                      {["常规", "加粗", "倾斜", "加粗 倾斜"].map(
                        (name, index) => (
                          <option key={name} value={index}>
                            {name}
                          </option>
                        ),
                      )}
                    </select>
                  </label>
                  <label>
                    <span>预设</span>
                    <select
                      aria-label="预设字号"
                      value={label}
                      onChange={(event) =>
                        applySize(String(sizePoints(event.target.value) ?? ""))
                      }
                    >
                      {custom && (
                        <option value={label} disabled>
                          自定义
                        </option>
                      )}
                      {documentSizeOptions.map((option) => (
                        <option key={option.value} value={option.value}>
                          {option.label}
                        </option>
                      ))}
                    </select>
                  </label>
                  <label>
                    <span>字号（磅）</span>
                    <Input
                      aria-label="字号"
                      type="number"
                      step="any"
                      max="512"
                      value={size}
                      aria-invalid={!validSize}
                      onChange={(event) => applySize(event.target.value)}
                    />
                  </label>
                </div>
              </fieldset>
              <fieldset>
                <legend>效果</legend>
                <div className="paragraph-settings__checklist font-settings__marks">
                  {(
                    [
                      ["bold", "加粗"],
                      ["italic", "斜体"],
                      ["underline", "下划线"],
                    ] as const
                  ).map(([key, label]) => (
                    <label key={key} className="paragraph-settings__check">
                      <input
                        type="checkbox"
                        ref={indeterminate(
                          patch[key] === undefined && mixed?.[key],
                        )}
                        checked={mark(key)}
                        onChange={(event) => update(key, event.target.checked)}
                      />
                      <span>{label}</span>
                    </label>
                  ))}
                  {(
                    [
                      [false, "删除线"],
                      [true, "双删除线"],
                    ] as const
                  ).map(([isDouble, label]) => (
                    <label key={label} className="paragraph-settings__check">
                      <input
                        type="checkbox"
                        ref={indeterminate(
                          patch.strikethrough === undefined &&
                            mixed?.[isDouble ? "doubleStrike" : "singleStrike"],
                        )}
                        checked={
                          strike &&
                          Boolean(double) === isDouble &&
                          (patch.strikethrough !== undefined ||
                            !mixed?.singleStrike)
                        }
                        onChange={(event) => {
                          const checked = event.target.checked;
                          setPatch((current) => ({
                            ...current,
                            strikethrough: checked,
                            doubleStrike: checked && isDouble,
                          }));
                        }}
                      />
                      <span>{label}</span>
                    </label>
                  ))}
                  {(
                    [
                      ["allCaps", "全部大写字母"],
                      ["smallCaps", "小型大写字母"],
                    ] as const
                  ).map(([effect, label]) => (
                    <label key={effect} className="paragraph-settings__check">
                      <input
                        type="checkbox"
                        ref={indeterminate(
                          patch.fontCaps === undefined && mixed?.[effect],
                        )}
                        checked={caps === effect}
                        onChange={(event) =>
                          update(
                            "fontCaps",
                            event.target.checked ? effect : null,
                          )
                        }
                      />
                      <span>{label}</span>
                    </label>
                  ))}
                  {(
                    [
                      ["superscript", "上标"],
                      ["subscript", "下标"],
                    ] as const
                  ).map(([v, label]) => (
                    <label key={v} className="paragraph-settings__check">
                      <input
                        type="checkbox"
                        ref={indeterminate(
                          patch.verticalAlign === undefined && mixed?.[v],
                        )}
                        checked={script === v}
                        onChange={(event) =>
                          update(
                            "verticalAlign",
                            event.target.checked ? v : null,
                          )
                        }
                      />
                      <span>{label}</span>
                    </label>
                  ))}
                </div>
                <div className="font-settings__sizes">
                  <label>
                    <span>线型</span>
                    <select
                      aria-label="下划线线型"
                      value={mixedLine ? "mixed" : underlined ? line : ""}
                      onChange={(event) => {
                        const next = event.target.value;
                        setPatch((current) => ({
                          ...current,
                          underline: !!next,
                          underlineStyle:
                            isUnderlineStyle(next) && next !== "solid"
                              ? next
                              : null,
                        }));
                      }}
                    >
                      {mixedLine && (
                        <option value="mixed" disabled>
                          混合
                        </option>
                      )}
                      <option value="">无</option>
                      {dialogUnderlineOptions.map(([key, name]) => (
                        <option key={key} value={key}>
                          {name}
                        </option>
                      ))}
                    </select>
                  </label>
                  <div className="font-settings__ink">
                    <span>下划线颜色</span>
                    <Popover
                      open={paletteOpen}
                      onOpenChange={setPaletteOpen}
                      placement="bottom-start"
                      role="presentation"
                      popupClassName="font-settings-popup"
                      content={
                        <ColorPalette
                          role="underline"
                          selectedColor={ink ?? null}
                          recentColors={recent}
                          onSelect={(next) => {
                            update("underlineColor", next);
                            setPaletteOpen(false);
                          }}
                        />
                      }
                    >
                      <button
                        type="button"
                        disabled={!underlined}
                        aria-label="下划线颜色"
                        aria-expanded={paletteOpen}
                        aria-haspopup="menu"
                      >
                        <i
                          style={{
                            backgroundColor: ink ?? color ?? "currentColor",
                          }}
                        />
                        {mixedInk ? "混合" : (ink ?? "自动")}
                        <Icon name="arrow-down" size={12} />
                      </button>
                    </Popover>
                  </div>
                  <div className="font-settings__color">
                    <label>
                      <span>字体颜色</span>
                      <input
                        type="color"
                        aria-label="字体颜色"
                        value={color?.slice(0, 7) || "#000000"}
                        onChange={(event) =>
                          update("color", event.target.value)
                        }
                      />
                    </label>
                    <button
                      type="button"
                      aria-label="自动字体颜色"
                      aria-pressed={!color}
                      onClick={() => update("color", null)}
                    >
                      自动
                    </button>
                  </div>
                </div>
              </fieldset>
            </div>
            {advanced && (
              <fieldset className="font-settings__advanced">
                <legend>字体间距</legend>
                <div className="font-settings__sizes">
                  <label>
                    <span>缩放（%）</span>
                    <Input
                      type="number"
                      min="1"
                      max="600"
                      step="1"
                      aria-label="字符缩放"
                      value={metrics.scaleText}
                      placeholder="混合"
                      aria-invalid={metrics.invalidScale}
                      onChange={(event) =>
                        metrics.setScaleText(event.target.value)
                      }
                    />
                  </label>
                  <label>
                    <span>间距</span>
                    <select
                      aria-label="间距方式"
                      value={metrics.mode}
                      onChange={(event) =>
                        metrics.changeMode(
                          event.target.value as typeof metrics.mode,
                        )
                      }
                    >
                      {metrics.mode === "" && (
                        <option value="" disabled>
                          混合
                        </option>
                      )}
                      {spacingModes.map((mode) => (
                        <option key={mode}>{mode}</option>
                      ))}
                    </select>
                  </label>
                  <label>
                    <span>值</span>
                    <Input
                      type="number"
                      min="0"
                      step={metrics.unit === "磅" ? "0.1" : "0.01"}
                      aria-label="间距值"
                      placeholder="混合"
                      aria-invalid={metrics.invalidSpacing}
                      value={metrics.input}
                      onChange={(event) =>
                        metrics.editSpacing(event.target.value)
                      }
                    />
                  </label>
                  <label>
                    <span>单位</span>
                    <select
                      aria-label="间距单位"
                      value={metrics.unit}
                      disabled={metrics.invalidSpacing}
                      onChange={(event) =>
                        metrics.changeUnit(
                          event.target.value as keyof typeof spacingUnits,
                        )
                      }
                    >
                      {Object.keys(spacingUnits).map((unit) => (
                        <option key={unit}>{unit}</option>
                      ))}
                    </select>
                  </label>
                </div>
                <label className="font-settings__grid">
                  <input
                    type="checkbox"
                    checked={patch.snapToGrid ?? value.snapToGrid ?? true}
                    ref={indeterminate(patch.snapToGrid === undefined && value.mixedGrid)}
                    onChange={(event) => update("snapToGrid", event.target.checked)}
                  />
                  定义文档网格时对齐网格
                </label>
              </fieldset>
            )}
            {!validSize && <p role="alert">字号必须大于 0 且不超过 512 磅。</p>}
            {metrics.invalidScale && (
              <p role="alert">缩放必须为 1 到 600 之间的整数。</p>
            )}
            {metrics.invalidSpacing && (
              <p role="alert">间距值不能为负，换算后不得超过 96 磅。</p>
            )}
            <fieldset>
              <legend>预览</legend>
              <div className="font-settings__preview">
                <span
                  style={{
                    fontFamily: font || undefined,
                    fontSize:
                      validSize && size ? size + "pt" : bodyFontSizePt + "pt",
                    letterSpacing: metrics.previewSpacing,
                    transform: "scaleX(" + metrics.previewScale / 100 + ")",
                    transformOrigin: "center",
                    color: color ?? undefined,
                    position: "relative",
                    top:
                      script === "superscript"
                        ? "-0.35em"
                        : script === "subscript"
                          ? "0.25em"
                          : undefined,
                    maxWidth: Math.min(100, 10000 / metrics.previewScale) + "%",
                    fontWeight: mark("bold") ? 700 : 400,
                    fontStyle: mark("italic") ? "italic" : "normal",
                    ...capsCss(caps),
                    ...decoration,
                    textDecorationLine:
                      underlined && !decoration.backgroundImage
                        ? "underline"
                        : strike && !underlined
                          ? "line-through"
                          : "none",
                    textDecorationStyle:
                      strike && !underlined && double
                        ? "double"
                        : decoration.textDecorationStyle,
                  }}
                >
                  {strike && underlined ? (
                    <s
                      style={{
                        textDecorationStyle: double ? "double" : "solid",
                      }}
                    >
                      {wave}
                    </s>
                  ) : (
                    wave
                  )}
                </span>
              </div>
            </fieldset>
          </div>
          <footer className="paragraph-settings__footer">
            <Button onClick={onClose}>取消</Button>
            <Button
              variant="primary"
              disabled={
                !validSize ||
                fontLoading ||
                westernLoading ||
                metrics.invalidScale ||
                metrics.invalidSpacing
              }
              onClick={() => onApply({ ...patch, ...metrics.changes })}
            >
              确定
            </Button>
          </footer>
        </section>
      </div>
    </Portal>
  );
}
