import { useId, useRef, useState } from "react";
import { MenuItem, MenuPanel, MenuSeparator } from "@open-office/ui";
import type { FullDocAdjustOp } from "../toolbar/documentBulkOps.js";

const groups = {
  一键删除: [
    ["clearAllFormat", "清除格式"],
    ["trimLeadingSpaces", "删除段前空格"],
    ["trimAllSpaces", "删除文中空格"],
    ["removeIndents", "移除缩进"],
    ["deleteEmptyParagraphs", "删除空段"],
    ["deleteBlankPages", "删除空白页"],
    ["removeAllLinks", "移除超链接"],
  ],
  段落处理: [
    ["fullToHalfWidth", "全角转换为半角"],
    ["halfToFullWidth", "半角转换为全角"],
    ["zhToEnPunct", "中文符号转换为英文"],
    ["enToZhPunct", "英文符号转换为中文"],
    ["breaksToParagraphs", "换行变段落"],
    ["cjkLatinSpacing", "中英文间距"],
    ["insertBlankParagraphs", "增加空段"],
  ],
} as const satisfies Record<string, readonly (readonly [FullDocAdjustOp, string])[]>;
type Group = keyof typeof groups;

export function FullDocumentMenu({ paginated, run }: { paginated: boolean; run: (op: FullDocAdjustOp) => void }) {
  const menuId = useId();
  const panel = useRef<HTMLDivElement>(null);
  const owner = useRef<HTMLButtonElement | null>(null);
  const [active, setActive] = useState<Group | null>(null);
  const show = (group: Group, button: HTMLButtonElement, focus = false) => {
    owner.current = button;
    setActive(group);
    if (focus) requestAnimationFrame(() => panel.current?.querySelector<HTMLButtonElement>("button:enabled")?.focus());
  };
  const anchor = owner.current?.closest('[role="menu"]')?.getBoundingClientRect();
  const left = anchor && anchor.right + 204 > window.innerWidth;
  const stack = left && anchor.left < 204;
  const reset = () => setActive(null);
  return (
    <div className="doc-adjust">
      <MenuPanel aria-label="全文调整" className="doc-adjust__main">
        <MenuItem onPointerEnter={reset} onClick={() => run("firstLineIndent2")}>
          段落首行缩进两字符
        </MenuItem>
        <MenuSeparator />
        {(Object.keys(groups) as Group[]).map((group) => (
          <MenuItem
            key={group}
            aria-label={group}
            aria-haspopup="menu"
            aria-expanded={active === group}
            aria-controls={active === group ? menuId : undefined}
            trailing={<span className="doc-adjust__arrow">›</span>}
            onPointerEnter={(e) => {
              if (e.pointerType === "mouse") show(group, e.currentTarget);
            }}
            onClick={(e) => show(group, e.currentTarget, true)}
            onKeyDown={(e) => {
              if (e.key === "ArrowRight") {
                e.preventDefault();
                show(group, e.currentTarget, true);
              }
            }}
          >
            {group}
          </MenuItem>
        ))}
        <MenuSeparator />
        <MenuItem onPointerEnter={reset} onClick={() => run("addParagraphSpacing")}>
          一键优化行距与段间距
        </MenuItem>
        <MenuItem onPointerEnter={reset} onClick={() => run("unifyBodyTypography")}>
          统一正文默认字体字号
        </MenuItem>
      </MenuPanel>
      {active && (
        <MenuPanel
          ref={panel}
          id={menuId}
          className="doc-adjust__sub"
          aria-label={active}
          style={
            stack
              ? { position: "static" }
              : {
                  [left ? "right" : "left"]: "100%",
                  top: Math.min((owner.current?.offsetTop ?? 0) - 6, window.innerHeight - (anchor?.top ?? 0) - 250),
                }
          }
          onKeyDown={(event) => {
            if (event.key === "ArrowLeft") {
              event.preventDefault();
              reset();
              owner.current?.focus();
            }
          }}
        >
          {groups[active].map(([op, label]) => {
            const disabled = op === "deleteBlankPages" && !paginated;
            return (
              <MenuItem
                key={op}
                aria-label={label}
                disabled={disabled}
                title={disabled ? "请先在视图中选择分页视图" :
                  op === "cjkLatinSpacing" ? "自动调整排版。按住 Shift 点击可改为插入空格" : undefined}
                onClick={(event) => run(op === "cjkLatinSpacing" && event.shiftKey ? "insertCjkSpaces" : op)}
              >
                {label}
              </MenuItem>
            );
          })}
        </MenuPanel>
      )}
    </div>
  );
}
