// @vitest-environment jsdom
import { act } from "react";
import { createRoot, type Root } from "react-dom/client";
import { renderToStaticMarkup } from "react-dom/server";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { Select } from "../src/controls/Select.js";

declare global {
  // eslint-disable-next-line no-var
  var IS_REACT_ACT_ENVIRONMENT: boolean | undefined;
}

describe("Select primitive", () => {
  let container: HTMLDivElement;
  let themeRoot: HTMLDivElement;
  let root: Root;

  beforeEach(() => {
    globalThis.IS_REACT_ACT_ENVIRONMENT = true;
    themeRoot = document.createElement("div");
    themeRoot.className = "oo-theme-root";
    document.body.append(themeRoot);
    container = document.createElement("div");
    themeRoot.append(container);
    root = createRoot(container);
  });

  afterEach(() => {
    act(() => root.unmount());
    themeRoot.remove();
  });

  it("renders a themed combobox trigger without a native <select> element", () => {
    const markup = renderToStaticMarkup(
      <Select aria-label="链接到" value="external">
        <option value="external">网址或邮箱</option>
        <option value="reference">文档书签</option>
      </Select>,
    );
    expect(markup).not.toContain("<select");
    expect(markup).toContain('role="combobox"');
    expect(markup).toContain("网址或邮箱");
    expect(markup).toContain("oo-select__chevron");
  });

  it("opens a custom listbox, selects an option, and fires onChange & onValueChange", () => {
    const onChange = vi.fn();
    const onValueChange = vi.fn();
    act(() => {
      root.render(
        <Select aria-label="链接到" value="external" onChange={onChange} onValueChange={onValueChange}>
          <option value="external">网址或邮箱</option>
          <option value="reference">文档书签</option>
          <option value="disabled" disabled>已禁用</option>
        </Select>,
      );
    });

    const trigger = container.querySelector<HTMLButtonElement>('[role="combobox"]')!;
    expect(trigger).not.toBeNull();
    expect(trigger.textContent).toContain("网址或邮箱");

    act(() => {
      trigger.click();
    });

    const options = Array.from(document.querySelectorAll<HTMLButtonElement>('[role="option"]'));
    expect(options).toHaveLength(3);
    expect(options[0]?.getAttribute("aria-selected")).toBe("true");
    expect(options[2]?.disabled).toBe(true);

    act(() => {
      options[1]!.click();
    });

    expect(onValueChange).toHaveBeenCalledWith("reference");
    expect(onChange).toHaveBeenCalledTimes(1);
    expect(onChange.mock.calls[0]?.[0]?.target?.value).toBe("reference");
    expect(document.querySelector('[role="listbox"]')).toBeNull();
  });

  it("renders optgroup labels and supports keyboard open/close", () => {
    act(() => {
      root.render(
        <Select aria-label="分组选择" defaultValue="b">
          <optgroup label="第一组">
            <option value="a">选项 A</option>
          </optgroup>
          <optgroup label="第二组">
            <option value="b">选项 B</option>
          </optgroup>
        </Select>,
      );
    });

    const trigger = container.querySelector<HTMLButtonElement>('[role="combobox"]')!;
    expect(trigger.textContent).toContain("选项 B");

    act(() => {
      trigger.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    });
    expect(document.querySelectorAll(".oo-select__group-label")).toHaveLength(2);

    act(() => {
      document.querySelector<HTMLElement>('[role="listbox"]')!.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true }),
      );
    });
    expect(document.querySelector('[role="listbox"]')).toBeNull();
  });
});
