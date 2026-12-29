// @vitest-environment jsdom
import { act } from "react";
import { createRoot } from "react-dom/client";
import { afterEach, expect, it, vi } from "vitest";
import { api } from "../src/api.js";
import { SeparateWindowSecurity, type FileAccess } from "../src/chrome/WatermarkDownload.js";

afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  document.body.replaceChildren();
});

const access: FileAccess = {
  artifactId: "doc",
  title: "文档",
  kind: "document",
  role: "owner",
  enforcedWatermark: true,
  watermark: "user-32",
  security: {
    version: 1,
    allowCopy: true,
    allowComments: true,
    watermark: false,
    caption: "",
    opacity: 12,
    fontSize: 20,
    angle: -24,
    color: "gray",
  },
};

it("安全设置核对失败时不挂载内容，重试后强制水印生效并在卸载时清理", async () => {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  const root = createRoot(document.body.appendChild(document.createElement("div")));
  vi.spyOn(api, "documentAccess").mockRejectedValueOnce(new TypeError("network")).mockResolvedValue(access);
  try {
    await act(async () =>
      root.render(
        <SeparateWindowSecurity id="doc">
          <article>正文</article>
        </SeparateWindowSecurity>,
      ),
    );
    expect(document.querySelector("article")).toBeNull();
    await act(async () => document.querySelector("button")!.click());
    expect(document.querySelector("article")?.textContent).toBe("正文");
    expect(document.querySelector(".space-watermark span")?.textContent).toBe("user-32");
    expect(document.documentElement.dataset.enforcedWatermark).toBe("true");
  } finally {
    act(() => root.unmount());
  }
  expect(document.documentElement.dataset.enforcedWatermark).toBeUndefined();
});

it("独立放映窗口忽略后返回的旧权限", async () => {
  vi.stubGlobal("IS_REACT_ACT_ENVIRONMENT", true);
  const root = createRoot(document.body.appendChild(document.createElement("div")));
  let resolve!: (value: FileAccess) => void;
  vi.spyOn(api, "documentAccess")
    .mockReturnValueOnce(new Promise((done) => { resolve = done; }))
    .mockResolvedValue(access);
  try {
    await act(async () =>
      root.render(
        <SeparateWindowSecurity id="doc">
          <article>演示</article>
        </SeparateWindowSecurity>,
      ),
    );
    expect(document.querySelector("article")).toBeNull();
    await act(async () => { window.dispatchEvent(new Event("focus")); });
    await act(async () => resolve({ ...access, enforcedWatermark: false, watermark: undefined }));
    expect(document.querySelector("article")?.textContent).toBe("演示");
    expect(document.querySelector(".space-watermark span")?.textContent).toBe("user-32");
    expect(document.querySelector("button")?.textContent).toBe("下载水印 PDF");
  } finally {
    act(() => root.unmount());
  }
});
