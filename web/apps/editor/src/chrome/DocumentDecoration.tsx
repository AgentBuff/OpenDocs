import { useState, type CSSProperties } from "react";
import { Popover } from "@open-office/ui";
import { RibbonIcon } from "./TencentRibbonIcons.js";
import { backgrounds } from "./documentBackgrounds.js";
import "../styles/document-decoration.css";

const key = "agentbuff.docs.readingAppearance";
const defaults = { background: "default", inverted: false, transparency: 0 };
const percent = (n: number) => Math.max(0, Math.min(100, Math.round(n)));
export function readAppearance(raw: string | null) {
  try {
    const value = JSON.parse(raw ?? "null");
    return {
      background: backgrounds.some((bg) => bg.id === value?.background)
        ? String(value.background)
        : "default",
      inverted: value?.inverted === true,
      transparency: Number.isFinite(value?.transparency)
        ? percent(value.transparency)
        : 0,
    };
  } catch {
    return defaults;
  }
}
export function useDocumentDecoration() {
  const [settings, setSettings] = useState(() => {
    try {
      return readAppearance(window.localStorage.getItem(key));
    } catch {
      return defaults;
    }
  });
  const [temporary, setTemporary] = useState(false);
  function update(change: Partial<typeof defaults>) {
    const next = { ...settings, ...change };
    setSettings(next);
    try {
      window.localStorage.setItem(key, JSON.stringify(next));
      setTemporary(false);
    } catch {
      setTemporary(true);
    }
  }
  const selected =
    backgrounds.find((bg) => bg.id === settings.background) ?? backgrounds[0]!;
  return {
    ...settings,
    temporary,
    select: (background: string) => update({ background }),
    toggle: () => update({ inverted: !settings.inverted }),
    setTransparency: (value: number) =>
      update({ transparency: percent(value) }),
    style:
      selected.id === "default"
        ? undefined
        : ({
            "--doc-background": selected.image,
            "--doc-transparency": settings.transparency + "%",
          } as CSSProperties),
  };
}
export type Decoration = ReturnType<typeof useDocumentDecoration>;

function Swatch({
  bg,
  selected,
  quick,
  choose,
}: {
  bg: (typeof backgrounds)[number];
  selected: boolean;
  quick?: boolean;
  choose: () => void;
}) {
  const label = quick ? "快捷背景 · " + bg.name : bg.name;
  return (
    <button
      type="button"
      className="doc-art"
      aria-label={label}
      title={label}
      aria-pressed={selected}
      onClick={choose}
    >
      <span className="doc-art__image" style={{ backgroundImage: bg.image }}>
        {selected && !quick && <small>使用中</small>}
      </span>
      {!quick && <span>{bg.name}</span>}
    </button>
  );
}
function Gallery({ value, close }: { value: Decoration; close?: () => void }) {
  return (
    <div className="doc-art-grid" role="group" aria-label="背景图库">
      {backgrounds.map((bg) => (
        <Swatch
          key={bg.id}
          bg={bg}
          selected={value.background === bg.id}
          choose={() => {
            value.select(bg.id);
            close?.();
          }}
        />
      ))}
    </div>
  );
}
export function QuickBackgrounds({ value }: { value: Decoration }) {
  const [open, setOpen] = useState(false);
  return (
    <div className="doc-art-quick" role="group" aria-label="背景">
      {["ridge-0", "bloom-0", "sky-0"].map((id) => (
        <Swatch
          key={id}
          quick
          bg={backgrounds.find((bg) => bg.id === id)!}
          selected={value.background === id}
          choose={() => value.select(id)}
        />
      ))}
      <Popover
        open={open}
        onOpenChange={setOpen}
        placement="bottom-end"
        role="presentation"
        popupClassName="oo-overlay--menu"
        content={
          <div className="doc-art-more" role="dialog" aria-label="全部背景">
            <Gallery value={value} close={() => setOpen(false)} />
          </div>
        }
      >
        <button
          type="button"
          aria-label="全部背景"
          title="全部背景"
          aria-expanded={open}
        >
          <RibbonIcon name="chevron-down" size={11} />
        </button>
      </Popover>
    </div>
  );
}
export function DecorationPanel({
  value,
  onClose,
}: {
  value: Decoration;
  onClose: () => void;
}) {
  const disabled = value.background === "default";
  const [draft, setDraft] = useState<string | null>(null);
  return (
    <aside
      className="doc-art-panel"
      aria-label="个性装扮"
      onKeyDown={(event) => {
        if (event.key === "Escape" && !event.defaultPrevented) {
          event.preventDefault();
          onClose();
        }
      }}
    >
      <header>
        个性装扮
        <button
          autoFocus
          type="button"
          aria-label="关闭个性装扮"
          onClick={onClose}
        >
          ×
        </button>
      </header>
      <div className="doc-art-panel__tab">
        <strong>背景</strong>
        <span>{value.temporary ? "仅本次生效" : "仅在此浏览器生效"}</span>
      </div>
      <Gallery value={value} />
      <footer>
        透明度
        <input
          aria-label="背景透明度"
          type="range"
          min={0}
          max={100}
          value={disabled ? 0 : value.transparency}
          disabled={disabled}
          onChange={(e) => value.setTransparency(e.target.valueAsNumber)}
        />
        <input
          aria-label="背景透明度百分比"
          type="number"
          min={0}
          max={100}
          disabled={disabled}
          value={disabled ? 0 : (draft ?? value.transparency)}
          onChange={(e) => {
            const n = e.target.valueAsNumber;
            setDraft(Number.isFinite(n) ? null : "");
            if (Number.isFinite(n)) value.setTransparency(n);
          }}
          onBlur={() => setDraft(null)}
          onKeyDown={(e) => {
            if (e.key === "Enter") e.currentTarget.blur();
          }}
        />
        %
      </footer>
    </aside>
  );
}
