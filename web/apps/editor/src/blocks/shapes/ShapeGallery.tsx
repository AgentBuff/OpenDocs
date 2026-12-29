import { useState } from "react";
import { MenuPanel } from "@open-office/ui";
import { shapeGroups, familiarShapes, type Shape } from "./catalog.js";
import "./shapes.css";

export function ShapeGallery({
  name,
  choose,
}: {
  name: string;
  choose: (id: string) => void;
}) {
  const [hover, setHover] = useState("");
  function tile(item: Shape) {
    return (
      <button
        type="button"
        className="shape-tile"
        key={item.id}
        role="menuitem"
        aria-label={item.name}
        title={item.name}
        data-preset={item.id}
        onFocus={() => setHover(item.name)}
        onPointerEnter={() => setHover(item.name)}
        onClick={() => choose(item.id)}
      >
        <svg
          viewBox="-7 -7 114 114"
          width={19}
          height={19}
          stroke="currentColor"
          fill="none"
          strokeWidth={5.4}
          strokeLinecap="round"
          strokeLinejoin="round"
          aria-hidden="true"
        >
          {item.path && <path d={item.path} />}
          {item.detail && <path d={item.detail} />}
        </svg>
      </button>
    );
  }
  return (
    <MenuPanel
      aria-label={name}
      className="shape-gallery"
      onKeyDown={(e) => {
        const key = e.key;
        if (!["ArrowRight", "ArrowLeft", "ArrowDown", "ArrowUp"].includes(key))
          return;
        const nodes = Array.from(
          e.currentTarget.querySelectorAll<HTMLButtonElement>(
            "[role=menuitem]",
          ),
        );
        const index = nodes.indexOf(e.target as HTMLButtonElement);
        if (index === -1) return;
        e.preventDefault();
        e.stopPropagation();
        if (key === "ArrowRight" || key === "ArrowLeft")
          nodes[index + (key === "ArrowRight" ? 1 : -1)]?.focus();
        else {
          const active = nodes[index];
          const row = (
            key === "ArrowUp"
              ? nodes.slice(0, index).reverse()
              : nodes.slice(index + 1)
          ).find((el) => el.offsetTop !== active.offsetTop);
          if (row)
            nodes
              .filter((el) => el.offsetTop === row.offsetTop)
              .sort(
                (a, b) =>
                  Math.abs(a.offsetLeft - active.offsetLeft) -
                  Math.abs(b.offsetLeft - active.offsetLeft),
              )[0]
              ?.focus();
        }
      }}
    >
      <div className="shape-gallery__heading">
        <strong>形状</strong>
        <span>{hover || "选择图形插入正文"}</span>
      </div>
      <div className="shape-gallery__body">
        {shapeGroups.map(({ title, items }) => (
          <section key={title} role="group" aria-label={title}>
            <div className="shape-group-title">{title}</div>
            <div className="shape-grid">{items.map(tile)}</div>
          </section>
        ))}
        <section aria-label="常用组合">
          <div className="shape-group-title">常用组合</div>
          <div className="shape-grid">{familiarShapes.map(tile)}</div>
        </section>
      </div>
    </MenuPanel>
  );
}
