// @vitest-environment jsdom
import { renderToStaticMarkup } from "react-dom/server";
import { expect, it } from "vitest";
import type { PresentationV5ChartSpec } from "@open-office/schema";
import { PresentationChartSvg } from "./PresentationChartSvg.js";

function render(chartType: PresentationV5ChartSpec["chartType"], values: number[]) {
  const spec: PresentationV5ChartSpec = {
    chartType, title: null, categories: values.map((_, index) => String(index + 1)),
    series: [{ name: "业绩", values, color: null }],
  };
  const markup = renderToStaticMarkup(<PresentationChartSvg spec={spec} />);
  expect(markup).not.toMatch(/NaN|Infinity/);
  return new DOMParser().parseFromString(markup, "text/html");
}

it.each(["bar", "column"] as const)("正负数在 %s 的零轴两侧按比例绘制", kind => {
  const doc = render(kind, [-10, 20]);
  const [loss, gain] = Array.from(doc.querySelectorAll("rect"), rect => ({
    x: Number(rect.getAttribute("x")), y: Number(rect.getAttribute("y")),
    width: Number(rect.getAttribute("width")), height: Number(rect.getAttribute("height")),
  }));
  if (kind === "bar") {
    expect(loss!.x + loss!.width).toBeCloseTo(gain!.x);
    expect(gain!.width).toBeCloseTo(2 * loss!.width);
  } else {
    expect(loss!.y).toBeCloseTo(gain!.y + gain!.height);
    expect(gain!.height).toBeCloseTo(2 * loss!.height);
  }
});

it("饼图只有一个正值时绘制整圆，全零时不生成扇区", () => {
  const doc = render("pie", [0, 5]);
  expect(doc.querySelectorAll("circle")).toHaveLength(1);
  expect(doc.querySelector("path")).toBeNull();
  expect(render("pie", [0, 0]).querySelector("path,circle")).toBeNull();
});

it("饼图展示分类图例，带符号的大数不会溢出图表", () => {
  const pie = render("pie", [1e308, 1e308]);
  expect(Array.from(pie.querySelectorAll("[data-legend] text"), el => el.textContent)).toEqual(["1", "2"]);
  expect(pie.querySelectorAll("path")).toHaveLength(2);
  const plot = render("column", [-1e308, 1e308]);
  expect(plot.querySelector("[data-legend] text")?.textContent).toBe("业绩");
  expect(Number(plot.querySelector("rect")?.getAttribute("height"))).toBeGreaterThan(50);
});

it("单点折线图有可见的数据点", () => {
  expect(render("line", [0]).querySelectorAll("circle")).toHaveLength(1);
});
