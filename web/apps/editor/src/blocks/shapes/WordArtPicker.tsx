import { useLayoutEffect, useRef, useState } from "react";
import { MenuItem, MenuPanel, Popover } from "@open-office/ui";
import { artById, artPresets } from "./catalog.js";
import { newWordArt, shapeSettings, shapeSvg } from "./shapeView.js";
import "./shapes.css";

function Sample({ id }: { id: string }) {
  const host = useRef<HTMLSpanElement>(null);
  useLayoutEffect(() => {
    const svg = shapeSvg(
      shapeSettings({
        ...newWordArt(id),
        label:
          id.startsWith("textRing") || id === "textCirclePour"
            ? "abcdefghij"
            : "abcde",
        width: 184,
        height: 100,
        fontPx: 44,
      }),
    );
    svg.querySelector("g")?.setAttribute("fill", "currentColor");
    host.current?.replaceChildren(svg);
  }, [id]);
  return <span ref={host} aria-hidden="true" />;
}

type Props = {
  area: "插入文本框" | "快捷插入 · 文本框" | "文本框格式";
  current?: string;
  choose: (id: string) => void;
};

export function WordArtPicker({ area, current, choose }: Props) {
  const [open, setOpen] = useState(false);
  const [hint, setHint] = useState("");
  const editing = area === "文本框格式";
  const label = "艺术字形状";
  const active = artById.get(current ?? "")?.name;
  const prompt = editing ? "更改当前文字的形状" : "选择形状插入正文";
  const tile = ({ name, id }: (typeof artPresets)[number]) => (
    <button
      key={id}
      type="button"
      role="menuitem"
      className="shape-tile"
      aria-label={name}
      title={name}
      aria-current={current === id ? true : undefined}
      data-art-preset={id}
      onPointerEnter={() => setHint(name)}
      onFocus={() => setHint(name)}
      onClick={() => {
        setOpen(false);
        choose(id);
      }}
    >
      <Sample id={id} />
    </button>
  );
  return (
    <Popover
      open={open}
      onOpenChange={(value) => {
        setOpen(value);
        setHint("");
      }}
      placement={editing ? "bottom-start" : "right-start"}
      role="presentation"
      popupClassName="oo-overlay--menu"
      content={
        <MenuPanel
          aria-label={area + " · 艺术字形状"}
          className="shape-gallery word-art-gallery"
          onKeyDown={(e) => {
            const items = Array.from(
              e.currentTarget.querySelectorAll<HTMLButtonElement>(
                "[data-art-preset]",
              ),
            );
            const i = items.indexOf(e.target as HTMLButtonElement);
            if (i < 0) return;
            const next = (
              {
                ArrowDown: i === 0 ? 1 : i + 4,
                ArrowUp: i <= 4 ? 0 : i - 4,
                ArrowRight: i + 1,
                ArrowLeft: i - 1,
              } as Record<string, number>
            )[e.key];
            if (next === undefined) return;
            e.stopPropagation();
            e.preventDefault();
            items[next]?.focus();
          }}
        >
          <div className="shape-gallery__heading">
            <strong>{label}</strong>
            <span aria-live="polite">{hint || active || prompt}</span>
          </div>
          <div className="shape-gallery__body">
            <div className="word-art-reset">
              {tile(artPresets[0])}
              <span>无转换</span>
            </div>
            <div className="shape-group-title">弯曲</div>
            <div className="word-art-grid">{artPresets.slice(1).map(tile)}</div>
          </div>
        </MenuPanel>
      }
    >
      {editing ? (
        <button
          aria-label={label}
          type="button"
          aria-haspopup="menu"
          title={active}
        >
          艺术字形状 ▾
        </button>
      ) : (
        <MenuItem
          aria-label={label}
          aria-haspopup="menu"
          trailing={<span>›</span>}
          onKeyDown={(e) => {
            if (e.key === "ArrowRight") {
              e.preventDefault();
              setOpen(true);
            }
          }}
        >
          {label}
        </MenuItem>
      )}
    </Popover>
  );
}
