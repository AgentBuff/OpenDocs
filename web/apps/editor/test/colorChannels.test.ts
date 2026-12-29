import { describe, it, expect } from "vitest";
import {
  channels,
  editChannel,
  readTint,
  toTint,
} from "../src/chrome/colorChannels.js";

describe("文档自定义色板", () => {
  it("RGB 六个色相分区与灰阶可来回转换", () => {
    const levels = [0, 1, 63, 127, 128, 191, 254, 255];
    for (const r of levels)
      for (const g of levels)
        for (const b of levels) {
          const back = channels(toTint(r, g, b));
          expect([back.r, back.g, back.b]).toEqual([r, g, b]);
        }
  });
  it("CSS 颜色支持短写、RGBA 与透明黑色", () => {
    for (const [raw, token] of [
      ["#0000", "#00000000"],
      ["000", "#000000"],
      ["#ABCD", "#aabbccdd"],
      ["#0110eAff", "#0110ea"],
      ["rgb(10, 17, 255)", "#0a11ff"],
      ["rgba(3,4,5,.5)", "#03040580"],
    ])
      expect(channels(readTint(raw)!).token).toBe(token);
  });
  it("保留所有透明度字节，调整色相和通道不来回换算百分比", () => {
    for (let a = 0; a <= 255; a++) {
      const base = toTint(0, 0, 0, a, 215);
      const changed = editChannel(base, "hex", "f0f0f0")!;
      expect(changed.h).toBe(215);
      expect(readTint(channels(changed).token)?.a).toBe(a);
      expect(editChannel(changed, "b", "119")?.a).toBe(a);
    }
  });
  it("拒绝越界、未完成和非法输入", () => {
    for (const v of [
      "#12",
      "#12345",
      "xyz",
      "#1234567",
      "#123456789",
      "rgba(1,2,3,1.1)",
      "rgb(0,0,256)",
    ])
      expect(readTint(v)).toBeNull();
    const base = readTint("#000")!;
    for (const v of ["", "-1", "101", "0.5", "1000"])
      expect(editChannel(base, "a", v)).toBeNull();
    for (const v of ["", "-1", "256", "0.5", "1e2"])
      expect(editChannel(base, "r", v)).toBeNull();
  });
});
