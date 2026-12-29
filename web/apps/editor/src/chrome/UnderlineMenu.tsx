import { useRef, useState, type ReactElement } from "react";
import { Icon, MenuItem, MenuPanel, MenuSectionTitle, Popover } from "@open-office/ui";
import { underlineCss, underlineNames, underlineOptions } from "../blocks/characterStyles.js";
import type { ToolbarSelectionState } from "../toolbar/selectionState.js";

export type CaptureUnderline = () => (attrs: Record<string, unknown | null>) => void;

interface Props {
  selection: ToolbarSelectionState;
  capture: CaptureUnderline;
  suggesting?: boolean;
  enabled: boolean;
  children: ReactElement;
}

/** Capture the range before focus moves into either menu. */
export function UnderlineMenu({ selection, capture, suggesting, enabled, children }: Props) {
  const [open, setOpen] = useState(false);
  const apply = useRef<ReturnType<CaptureUnderline> | null>(null);
  return (
    <Popover
      open={open}
      returnFocus={false}
      onOpenChange={(next) => {
        apply.current = next ? capture() : null;
        setOpen(next);
      }}
      placement="bottom-start"
      role="presentation"
      popupClassName="oo-overlay--menu"
      content={
        <MenuPanel className="oo-menu-panel--toolbar-mode" role="menu" aria-label="下划线样式">
          <MenuSectionTitle>下划线样式</MenuSectionTitle>
          {underlineOptions.map(([style, label]) => (
            <MenuItem
              key={style}
              aria-label={label}
              icon={
                selection.marks.underline && (selection.underlineStyle ?? "solid") === style ? (
                  <Icon name="check" />
                ) : undefined
              }
              onClick={() => {
                setOpen(false);
                if (enabled)
                  apply.current?.(
                    suggesting
                      ? { underlineStyle: style }
                      : { underline: true, underlineStyle: style === "solid" ? null : style },
                  );
                apply.current = null;
              }}
            >
              <span className="doc-underline-option">
                {underlineNames[style]}
                <span aria-hidden="true" style={underlineCss(style)}>
                  {" ".repeat(16)}
                </span>
              </span>
            </MenuItem>
          ))}
        </MenuPanel>
      }
    >
      {children}
    </Popover>
  );
}
