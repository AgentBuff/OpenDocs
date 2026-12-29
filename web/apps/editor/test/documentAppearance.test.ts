import { describe, expect, it } from "vitest";
import { readAppearance } from "../src/chrome/DocumentDecoration.js";
import { backgrounds } from "../src/chrome/documentBackgrounds.js";

describe("本机阅读偏好", () => {
  it("损坏、缺失和外部 URL 均不能注入背景", () => {
    for (const raw of [
      null,
      "{",
      "[]",
      JSON.stringify({
        inverted: "true",
        background: "url(https://example.com)",
        transparency: "75",
      }),
    ]) {
      expect(readAppearance(raw)).toEqual({
        background: "default",
        inverted: false,
        transparency: 0,
      });
    }
  });
  it("复用内置 ID，透明度限制为 0 至 100 的整数", () => {
    for (const [input, expected] of [
      [-1, 0],
      [36.6, 37],
      [140, 100],
    ]) {
      expect(
        readAppearance(
          JSON.stringify({
            background: "sky-0",
            inverted: true,
            transparency: input,
          }),
        ),
      ).toEqual({
        background: "sky-0",
        inverted: true,
        transparency: expected,
      });
    }
  });
  it("默认项及 59 张独立背景无需联网", () => {
    expect(backgrounds).toHaveLength(60);
    expect(new Set(backgrounds.map((bg) => bg.id)).size).toBe(60);
    for (const bg of backgrounds.slice(1)) {
      expect(bg.image).toMatch(
        /^(url\("data:image\/svg\+xml,|linear-gradient\()/,
      );
      expect(decodeURIComponent(bg.image)).not.toMatch(/href=|<script|<image/);
    }
  });
});
