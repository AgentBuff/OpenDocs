import {
  Children,
  Fragment,
  forwardRef,
  isValidElement,
  useEffect,
  useId,
  useMemo,
  useRef,
  useState,
  type ButtonHTMLAttributes,
  type ChangeEvent,
  type KeyboardEvent as ReactKeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type ReactElement,
  type ReactNode,
} from "react";
import { Popover } from "../overlay/components.js";
import { cx } from "../shared/cx.js";
import { controlClass } from "./shared.js";
import type { ControlStyleProps } from "./types.js";

export interface SelectOptionItem {
  value: string;
  label: ReactNode;
  disabled?: boolean;
  group?: string;
}

export interface SelectProps
  extends Omit<ButtonHTMLAttributes<HTMLButtonElement>, "value" | "defaultValue" | "onChange">,
    ControlStyleProps {
  value?: string | number | readonly string[];
  defaultValue?: string | number | readonly string[];
  name?: string;
  placeholder?: ReactNode;
  options?: readonly SelectOptionItem[];
  onChange?: (event: ChangeEvent<HTMLSelectElement>) => void;
  onValueChange?: (value: string) => void;
  popupClassName?: string;
  /** Keep compact content-fitted width instead of stretching to 100%. */
  inline?: boolean;
  /** Match popup min-width to trigger width (defaults to true). */
  matchWidth?: boolean;
}

function normalizeValue(raw: string | number | readonly string[] | undefined): string | undefined {
  if (raw === undefined) return undefined;
  if (Array.isArray(raw)) return raw[0] !== undefined ? String(raw[0]) : "";
  return String(raw);
}

function extractText(node: ReactNode): string {
  if (typeof node === "string" || typeof node === "number") return String(node);
  if (Array.isArray(node)) return node.map(extractText).join("");
  if (isValidElement<{ children?: ReactNode }>(node)) return extractText(node.props.children);
  return "";
}

function collectSelectOptions(children: ReactNode, group?: string, target: SelectOptionItem[] = []): SelectOptionItem[] {
  Children.forEach(children, (child) => {
    if (!isValidElement(child)) return;
    if (child.type === Fragment) {
      collectSelectOptions((child.props as { children?: ReactNode }).children, group, target);
      return;
    }
    if (child.type === "optgroup") {
      const props = child.props as { label?: string; disabled?: boolean; children?: ReactNode };
      const groupItems: SelectOptionItem[] = [];
      collectSelectOptions(props.children, props.label ?? group, groupItems);
      for (const item of groupItems) {
        target.push(props.disabled ? { ...item, disabled: true } : item);
      }
      return;
    }
    if (child.type === "option") {
      const props = child.props as { value?: string | number; disabled?: boolean; children?: ReactNode };
      const label = props.children ?? props.value ?? "";
      const rawValue = props.value !== undefined ? String(props.value) : extractText(label);
      target.push({
        value: rawValue,
        label,
        disabled: Boolean(props.disabled),
        group,
      });
    }
  });
  return target;
}

/**
 * Themed accessible dropdown select primitive. Accepts either declarative
 * `<option>` / `<optgroup>` children (drop-in replacement for native `<select>`)
 * or a structured `options` array, rendering a crisp combobox trigger and
 * portal-layered listbox menu with full keyboard navigation.
 */
export const Select = forwardRef<HTMLButtonElement, SelectProps>(function Select(
  {
    className,
    popupClassName,
    size = "md",
    status = "default",
    inline = false,
    matchWidth = true,
    value,
    defaultValue,
    name,
    placeholder,
    options,
    children,
    disabled,
    onChange,
    onValueChange,
    onKeyDown,
    onClick,
    ...props
  },
  ref,
) {
  const generatedId = useId();
  const cleanId = generatedId.replace(/:/g, "");
  const listboxId = `oo-select-list-${cleanId}`;
  const ownerId = `oo-select-${cleanId}`;

  const items = useMemo<readonly SelectOptionItem[]>(
    () => options ?? collectSelectOptions(children),
    [children, options],
  );
  const controlledValue = normalizeValue(value);
  const initialDefault = normalizeValue(defaultValue) ?? items.find((item) => !item.disabled)?.value ?? items[0]?.value ?? "";
  const [internalValue, setInternalValue] = useState(initialDefault);
  const [open, setOpen] = useState(false);

  const selectedValue = controlledValue !== undefined ? controlledValue : internalValue;
  const selectedIndex = items.findIndex((item) => item.value === selectedValue);
  const [activeIndex, setActiveIndex] = useState(() => (selectedIndex >= 0 ? selectedIndex : 0));
  const optionRefs = useRef<Array<HTMLButtonElement | null>>([]);
  const enabledIndexes = useMemo(
    () => items.map((item, index) => (item.disabled ? -1 : index)).filter((index) => index >= 0),
    [items],
  );

  useEffect(() => {
    if (selectedIndex >= 0 && !items[selectedIndex]?.disabled) {
      setActiveIndex(selectedIndex);
    }
  }, [items, selectedIndex]);

  useEffect(() => {
    if (!open) return;
    const targetIndex = selectedIndex >= 0 && !items[selectedIndex]?.disabled
      ? selectedIndex
      : enabledIndexes[0];
    if (targetIndex !== undefined) {
      setActiveIndex(targetIndex);
      requestAnimationFrame(() => {
        optionRefs.current[targetIndex]?.scrollIntoView({ block: "nearest" });
      });
    }
  }, [enabledIndexes, items, open, selectedIndex]);

  const selectedOption = selectedIndex >= 0 ? items[selectedIndex] : undefined;
  const displayLabel = selectedOption?.label ?? placeholder ?? items[0]?.label ?? "";
  const isPlaceholder = !selectedOption && placeholder !== undefined;

  const commitValue = (nextValue: string, index: number) => {
    const option = items[index];
    if (!option || option.disabled) return;
    if (controlledValue === undefined) setInternalValue(nextValue);
    setActiveIndex(index);
    setOpen(false);
    if (nextValue !== selectedValue) {
      onValueChange?.(nextValue);
      if (onChange) {
        const syntheticTarget = { value: nextValue, name: name ?? "" } as HTMLSelectElement;
        const syntheticEvent = {
          target: syntheticTarget,
          currentTarget: syntheticTarget,
          preventDefault: () => undefined,
          stopPropagation: () => undefined,
        } as ChangeEvent<HTMLSelectElement>;
        onChange(syntheticEvent);
      }
    }
  };

  const focusOption = (index: number) => {
    const target = enabledIndexes.includes(index) ? index : enabledIndexes[0];
    if (target === undefined) return;
    setActiveIndex(target);
    requestAnimationFrame(() => {
      const node = optionRefs.current[target];
      node?.focus({ preventScroll: true });
      node?.scrollIntoView({ block: "nearest" });
    });
  };

  const handleTriggerKeyDown = (event: ReactKeyboardEvent<HTMLButtonElement>) => {
    onKeyDown?.(event);
    if (event.defaultPrevented || disabled) return;
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      event.stopPropagation();
      setOpen(true);
      const nextIndex = selectedIndex >= 0 ? selectedIndex : (enabledIndexes[0] ?? 0);
      focusOption(nextIndex);
    } else if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      event.stopPropagation();
      setOpen((current) => !current);
    } else if (event.key === "Escape" && open) {
      event.preventDefault();
      event.stopPropagation();
      setOpen(false);
    }
  };

  const handleListKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      setOpen(false);
      return;
    }
    if (event.key === "Tab") {
      setOpen(false);
      return;
    }
    if (enabledIndexes.length === 0) return;
    const currentPos = enabledIndexes.indexOf(activeIndex);
    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      event.preventDefault();
      event.stopPropagation();
      const delta = event.key === "ArrowDown" ? 1 : -1;
      const nextPos = currentPos < 0
        ? (delta > 0 ? 0 : enabledIndexes.length - 1)
        : (currentPos + delta + enabledIndexes.length) % enabledIndexes.length;
      focusOption(enabledIndexes[nextPos]);
    } else if (event.key === "Home") {
      event.preventDefault();
      event.stopPropagation();
      focusOption(enabledIndexes[0]);
    } else if (event.key === "End") {
      event.preventDefault();
      event.stopPropagation();
      focusOption(enabledIndexes[enabledIndexes.length - 1]);
    } else if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      event.stopPropagation();
      const item = items[activeIndex];
      if (item && !item.disabled) commitValue(item.value, activeIndex);
    }
  };

  let renderedGroup: string | undefined;

  return (
    <Popover
      open={disabled ? false : open}
      onOpenChange={(nextOpen) => {
        if (disabled) return;
        setOpen(nextOpen);
      }}
      placement="bottom-start"
      offset={5}
      matchWidth={matchWidth}
      role="presentation"
      className={cx("oo-select__anchor", inline && "oo-select__anchor--inline")}
      popupClassName={cx("oo-select__popover", popupClassName)}
      content={(
        <div
          id={listboxId}
          className="oo-select__listbox"
          role="listbox"
          aria-label={props["aria-label"]}
          data-oo-overlay-owner-id={ownerId}
          data-oo-select-open="true"
          onKeyDown={handleListKeyDown}
          onMouseDown={(event) => event.stopPropagation()}
          onClick={(event) => event.stopPropagation()}
        >
          {items.length === 0 ? (
            <div className="oo-select__empty">暂无可选项</div>
          ) : (
            items.map((option, index) => {
              const showGroupHeader = option.group && option.group !== renderedGroup;
              if (option.group) renderedGroup = option.group;
              const isSelected = option.value === selectedValue;
              return (
                <Fragment key={`${option.group ?? ""}-${option.value}-${index}`}>
                  {showGroupHeader && (
                    <div className="oo-select__group-label" role="presentation">{option.group}</div>
                  )}
                  <button
                    ref={(element) => { optionRefs.current[index] = element; }}
                    type="button"
                    role="option"
                    aria-selected={isSelected}
                    aria-disabled={option.disabled || undefined}
                    disabled={option.disabled}
                    tabIndex={index === activeIndex ? 0 : -1}
                    className={cx(
                      "oo-select__option",
                      size === "sm" && "oo-select__option--sm",
                      isSelected && "is-selected",
                    )}
                    onMouseEnter={() => { if (!option.disabled) setActiveIndex(index); }}
                    onMouseDown={(event) => event.preventDefault()}
                    onClick={(event) => {
                      event.stopPropagation();
                      commitValue(option.value, index);
                    }}
                  >
                    <span className="oo-select__option-label">{option.label}</span>
                    {isSelected && (
                      <svg className="oo-select__check" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                        <path d="M3.5 8.3 6.6 11.4 12.6 4.8" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
                      </svg>
                    )}
                  </button>
                </Fragment>
              );
            })
          )}
        </div>
      )}
    >
      <button
        {...props}
        ref={ref}
        type="button"
        role="combobox"
        aria-haspopup="listbox"
        aria-controls={listboxId}
        aria-invalid={status === "danger" || undefined}
        data-oo-overlay-trigger-id={ownerId}
        disabled={disabled}
        className={controlClass(cx("oo-select", inline && "oo-select--inline"), { size, status, className })}
        onKeyDown={handleTriggerKeyDown}
        onClick={(event: ReactMouseEvent<HTMLButtonElement>) => {
          event.stopPropagation();
          onClick?.(event);
        }}
      >
        <span className={cx("oo-select__value", isPlaceholder && "is-placeholder")}>{displayLabel}</span>
        <svg className="oo-select__chevron" viewBox="0 0 16 16" fill="none" aria-hidden="true">
          <path d="M4.2 6.2 8 10l3.8-3.8" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
      </button>
    </Popover>
  );
});

export type SelectChildElement = ReactElement<{ value?: string | number; disabled?: boolean; children?: ReactNode }>;
