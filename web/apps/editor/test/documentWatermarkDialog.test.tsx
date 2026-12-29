// @vitest-environment jsdom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, expect, it, vi } from "vitest";
import { DEFAULT_WATERMARK, DocumentWatermarkDialog } from "../src/chrome/DocumentRibbonPanels.js";

afterEach(() => {
  vi.unstubAllGlobals();
  document.body.replaceChildren();
});

it("keeps the local draft and blocks both writes when the saved watermark changes", () => {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  const root = createRoot(document.body.appendChild(document.createElement("div")));
  const onApply = vi.fn(), onClose = vi.fn();
  const render = (text: string) => act(() => root.render(
    <DocumentWatermarkDialog value={{ ...DEFAULT_WATERMARK, enabled: true, text }} onApply={onApply} onClose={onClose} />,
  ));
  const button = (text: string) => Array.from(document.querySelectorAll("button")).find(el => el.textContent === text)!;
  try {
    render("初稿");
    act(() => button("密集型").click());
    render("初稿");
    expect(button("密集型").classList.contains("is-active")).toBe(true);
    expect(button("应用水印").disabled).toBe(false);
    render("远端改动");
    expect(document.querySelector<HTMLInputElement>('input[type="text"]')?.value).toBe("初稿");
    expect(document.querySelector('[role="alert"]')?.textContent).toContain("文档水印已更新");
    for (const label of ["应用水印", "清除水印"]) {
      expect(button(label).disabled).toBe(true);
      act(() => button(label).click());
    }
    expect(onApply).not.toHaveBeenCalled();
    act(() => button("关闭").click());
    expect(onClose).toHaveBeenCalledOnce();
    act(() => root.render(null));
    render("远端改动");
    expect(document.querySelector<HTMLInputElement>('input[type="text"]')?.value).toBe("远端改动");
    expect(button("宽松型").classList.contains("is-active")).toBe(true);
    act(() => button("清除水印").click());
    expect(onApply).toHaveBeenCalledWith(expect.objectContaining({ text: "远端改动", enabled: false }));
  } finally { act(() => root.unmount()); }
});
