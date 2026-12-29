import { useState } from "react";
import { readTint, channels } from "./colorChannels.js";
import { ColorMixer } from "./ColorMixer.js";

import { Icon } from "@open-office/ui";

export type ColorValue = string | null;
export type ColorRole = "text" | "highlight" | "shading" | "fill";

interface ColorPaletteProps {
  role: ColorRole | "underline";
  selectedColor: ColorValue;
  recentColors: readonly string[];
  onSelect: (color: ColorValue) => void;
}

/**
 * Tencent Docs-style color surface shared by text color and highlight color.
 * The palette is a view only: selection is handed back to the editor session
 * by the toolbar, so this component never mutates document state itself.
 */
export function ColorPalette({
  role,
  selectedColor,
  recentColors,
  onSelect,
}: ColorPaletteProps) {
  const [custom, setCustom] = useState(false);
  const [expanded, setExpanded] = useState(role !== "highlight");
  const [original] = useState(() => {
    const initial = selectedColor && readTint(selectedColor);
    return initial ? channels(initial).token : null;
  });
  const label = {
    underline: "下划线颜色",
    text: "字体颜色",
    highlight: "文字高亮",
    shading: "底纹颜色",
    fill: "单元格填充颜色",
  }[role];

  if (custom)
    return (
      <div
        className="toolbar-color-panel"
        role="menu"
        aria-label={label + "选择"}
      >
        <ColorMixer
          initial={original ?? (role === "text" ? "#333333" : "#000000")}
          opacity={role !== "fill"}
          onApply={onSelect}
          onBack={() => setCustom(false)}
        />
      </div>
    );
  return (
    <div
      className={
        "toolbar-color-panel" +
        (!expanded ? " toolbar-color-panel--compact" : "")
      }
      role="menu"
      aria-label={`${label}选择`}
    >
      <button
        className="toolbar-color-default"
        type="button"
        role="menuitemradio"
        aria-checked={original === null}
        onMouseDown={(event) => event.preventDefault()}
        onClick={() => onSelect(null)}
      >
        {role === "underline"
          ? "自动"
          : role === "shading" || role === "highlight"
            ? "无颜色"
            : "默认"}
      </button>

      {!expanded ? (
        <>
          <div
            className="doc-highlight-swatches"
            role="group"
            aria-label="高亮颜色"
          >
            {HIGHLIGHTS.map(([name, color]) => (
              <ColorSwatch
                key={color}
                label={"高亮 " + name + " " + color}
                color={color}
                selected={original?.toLowerCase() === color}
                onSelect={onSelect}
              />
            ))}
          </div>
          <button
            type="button"
            className="toolbar-color-more"
            role="menuitem"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setExpanded(true)}
          >
            扩展色板
            <Icon name="arrow-right" />
          </button>
        </>
      ) : (
        <>
          <div
            className="toolbar-color-theme-grid"
            role="group"
            aria-label="主题色"
          >
            {THEME_COLORS.map((color, index) => (
              <ColorSwatch
                key={`theme-${index}`}
                label={`主题色 ${index + 1} ${color}`}
                color={color}
                selected={original?.toLowerCase() === color.toLowerCase()}
                onSelect={onSelect}
              />
            ))}
          </div>

          <div className="toolbar-color-section-title">标准色</div>
          <div
            className="toolbar-color-standard-row"
            role="group"
            aria-label="标准色"
          >
            {STANDARD_COLORS.map((color) => (
              <ColorSwatch
                key={color}
                label={`标准色 ${color}`}
                color={color}
                selected={original?.toLowerCase() === color.toLowerCase()}
                onSelect={onSelect}
              />
            ))}
          </div>

          <div className="toolbar-color-section-title">最近使用</div>
          <div
            className="toolbar-color-recent-row"
            role="group"
            aria-label="最近使用"
          >
            {recentColors.length === 0 ? (
              <span
                className="toolbar-color-empty"
                aria-label="暂无最近使用颜色"
              >
                暂无
              </span>
            ) : (
              recentColors
                .slice(0, 10)
                .map((color) => (
                  <ColorSwatch
                    key={`recent-${color}`}
                    label={`最近使用 ${color}`}
                    color={color}
                    selected={original?.toLowerCase() === color.toLowerCase()}
                    onSelect={onSelect}
                  />
                ))
            )}
          </div>

          <button
            className="toolbar-color-more"
            type="button"
            role="menuitem"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => setCustom(true)}
          >
            <span className="toolbar-color-spectrum" aria-hidden="true" />
            <span>更多颜色</span>
            <Icon name="arrow-right" />
          </button>
        </>
      )}
    </div>
  );
}

function ColorSwatch({
  label,
  color,
  selected,
  onSelect,
}: {
  label: string;
  color: string;
  selected: boolean;
  onSelect: (color: string) => void;
}) {
  return (
    <button
      className="toolbar-color-swatch"
      type="button"
      role="menuitemradio"
      aria-checked={selected}
      aria-label={label}
      title={color}
      style={{ backgroundColor: color }}
      onMouseDown={(event) => event.preventDefault()}
      onClick={() => onSelect(color)}
    />
  );
}

// Match the fifteen Word highlight names handled by oo-docx, in ribbon order.
const HIGHLIGHTS = [
  ["黄色", "#ffff00"],
  ["亮绿", "#00ff00"],
  ["青色", "#00ffff"],
  ["洋红", "#ff00ff"],
  ["蓝色", "#0000ff"],
  ["红色", "#ff0000"],
  ["深蓝", "#000080"],
  ["深青", "#008080"],
  ["深绿", "#008000"],
  ["深洋红", "#800080"],
  ["深红", "#800000"],
  ["深黄", "#808000"],
  ["深灰", "#808080"],
  ["浅灰", "#c0c0c0"],
  ["黑色", "#000000"],
] as const;
const THEME_COLORS = [
  "#ffffff",
  "#000000",
  "#414a5e",
  "#2865f0",
  "#1098f7",
  "#2b9060",
  "#d73532",
  "#fa821e",
  "#f4bd00",
  "#9034cc",
  "#f0f0f0",
  "#747474",
  "#f2f3f5",
  "#e2ecff",
  "#e2f4ff",
  "#e6f7ee",
  "#ffe6e6",
  "#fff1e6",
  "#fff8df",
  "#fce9ff",
  "#d4d4d4",
  "#525252",
  "#bec4cd",
  "#c2d8ff",
  "#c1e8ff",
  "#bee8d3",
  "#ffc4c4",
  "#ffdab9",
  "#ffeba4",
  "#f0c6ff",
  "#b8b8b8",
  "#363636",
  "#778298",
  "#8eb8ff",
  "#8ed9ff",
  "#8ed2b0",
  "#ff9191",
  "#ffb679",
  "#ffe16c",
  "#d487ff",
  "#a2a2a2",
  "#222222",
  "#303747",
  "#1d4aaf",
  "#1272ac",
  "#247348",
  "#9c2424",
  "#ae571a",
  "#9a7400",
  "#5c2481",
  "#898989",
  "#121212",
  "#22252e",
  "#112861",
  "#0c3757",
  "#13432d",
  "#511212",
  "#592b0f",
  "#534000",
  "#331545",
] as const;
const STANDARD_COLORS = [
  "#c00000",
  "#ff0000",
  "#ffc000",
  "#ffff00",
  "#92d050",
  "#00b050",
  "#00b0f0",
  "#0070c0",
  "#002060",
  "#7030a0",
] as const;
