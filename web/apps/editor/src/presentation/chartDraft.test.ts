import { expect, it } from "vitest";
import type { PresentationV5ChartSpec } from "@open-office/schema";
import { chartCategoriesDraft, chartSeriesDraft, chartTableDraft, parseChartInspectorDraft } from "./chartDraft.js";

const previous: PresentationV5ChartSpec = {
  chartType: "line", title: "业绩",
  categories: ["北,东", "华南，西南", ' "重点" ', "线\n上"],
  series: [
    { name: "实际:净额", values: [-2.5, 0, 12, 3.5], color: {type:"theme",value:"accent2"} },
    { name: "目标", values: [5, 8, 9, 12], color: null },
  ],
};
const draft = {previous, title:"业绩", chartType:previous.chartType};

it("分类中的逗号、引号、换行及系列名中的冒号可以再次编辑", () => {
  expect(parseChartInspectorDraft({...draft,categories:chartCategoriesDraft(previous),seriesText:chartSeriesDraft(previous)})).toEqual(previous);
});

it("从表格粘贴多系列并交换系列顺序时颜色跟随名称", () => {
  const fields=chartTableDraft("片区\t目标\t实际:净额\r\n西,南\t1\t-2.5\r\n华北\t2\t0\r\n");
  expect(parseChartInspectorDraft({...draft,...fields})).toMatchObject({
    categories:["西,南","华北"],
    series:[{name:"目标",color:null,values:[1,2]},{name:"实际:净额",color:previous.series[0]!.color,values:[-2.5,0]}],
  });
});

it.each(["计划：1，", "计划: ,2", "计划: 2, 1e900", "计划: 0xFF, 0", "计划: 1, 2\n计划: 2, 3"])("拒绝无效或重复的系列 %s", seriesText => {
  expect(() => parseChartInspectorDraft({...draft,categories:"甲，乙",seriesText})).toThrow();
});

it("拒绝空分类、不完整表格与粘贴到饼图的负数", () => {
  expect(() => chartTableDraft("类别\t数量\n甲\t10\n乙")).toThrow();
  expect(() => parseChartInspectorDraft({...draft,categories:"A,,B",seriesText:"计划: 1,2"})).toThrow();
  expect(() => parseChartInspectorDraft({...draft,chartType:"pie",...chartTableDraft("类别\t数量\n甲\t-1")})).toThrow(/负数/);
});
