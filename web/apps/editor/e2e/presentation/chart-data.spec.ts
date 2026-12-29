import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import type { PresentationDeck } from "@open-office/schema/artifact";
import { insertFixture } from "../support/insertFixture.js";
import { checkedControl } from "../support/toolbarChecks.js";
import { deleteFixture } from "../support/fixtures.js";

function chartData(deck: PresentationDeck) {
  return deck.slides.map(slide => slide.nodes.map(({ name, kind, transform }) => ({ name, kind, transform })));
}

test("图表侧栏粘贴表格，校验、撤销和重做，四种原生图表下载再导入后继续编辑", async ({ page, request, context }, info) => {
  const { id, insert, item, button, snapshot, commit, remove } = await insertFixture(request, page, "presentation");
  const api = "http://127.0.0.1:8788/api/artifacts/";
  const title = page.getByLabel("图表标题", { exact: true });
  const categories = page.getByLabel("图表分类", { exact: true });
  const series = page.getByLabel("图表数据系列", { exact: true });
  const apply = button("应用图表数据");
  const stage = page.locator(".presentation-studio__stage");
  const edit = button("编辑图表");
  const mark = (name: string) => checkedControl("幻灯片", "图表数据", name);
  const paste = async (text: string) => {
    await series.focus();
    await page.evaluate(value => navigator.clipboard.writeText(value), text);
    await series.press("ControlOrMeta+v");
  };
  await context.grantPermissions(["clipboard-read", "clipboard-write"]);
  try {
    await commit(() => insert("空白页面"));
    await commit(async () => { await insert("图表"); await item("折线图").click(); });
    await edit.click();
    await expect(series).toBeEditable();
    mark("编辑图表");
    const initial = await snapshot();
    await title.fill("季度结余 & 预算");
    await page.getByRole("combobox", { name: "图表类型" }).click();
    await page.getByRole("option", { name: "柱状图", exact: true }).click();
    await categories.fill("华北，华南");
    await series.fill("预算：12，");
    await apply.click();
    await expect(page.getByRole("alert")).toContainText("第 2 个数值无效");
    await paste("片区\t预算\t实际\n华东\t42\t36\n华南\t16");
    await expect(page.getByRole("alert")).toContainText("列数一致");
    await expect(categories).toHaveValue("华北，华南");
    await expect(series).toHaveValue("预算：12，");
    await paste("片区\t预算\t实际:净额\n东,南\t42\t-3.25\n华北\t36\t0\n西部\t68\t55\n");
    await expect(categories).toHaveValue('"东,南", 华北, 西部');
    await expect(series).toHaveValue("预算: 42, 36, 68\n实际:净额: -3.25, 0, 55");
    await expect(page.getByRole("alert")).toHaveCount(0);
    expect(await snapshot()).toEqual(initial);
    const saved = await commit(() => apply.click());
    expect(saved.slides[0]!.nodes[0]?.kind).toEqual({type:"chart", data:{spec:{
      chartType:"column",title:"季度结余 & 预算",categories:["东,南","华北","西部"],
      series:[{name:"预算",values:[42,36,68],color:null},{name:"实际:净额",values:[-3.25,0,55],color:null}],
    }}});
    await expect(page.locator('.presentation-studio__thumbnail [data-chart="column"] rect')).toHaveCount(6);
    const legend = page.locator(".presentation-studio__thumbnail [data-legend] text");
    await expect(legend).toHaveText(["预算", "实际:净额"]);
    for (const label of ["图表类型","图表标题","图表分类","图表数据系列","应用图表数据"]) mark(label);
    await info.attach("chart-panel.png",{body:await page.screenshot(),contentType:"image/png"});
    await button("关闭对象检查器").click();
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    expect(chartData(await commit(() => button("撤销").click()))).toEqual(chartData(initial.model));
    expect(chartData(await commit(() => button("重做").click()))).toEqual(chartData(saved));
    for (const label of ["条形图","折线图","饼图"]) {
      await commit(() => insert("空白页面"));
      await commit(async () => { await insert("图表"); await item(label).click(); });
    }
    await page.getByRole("tab", { name:"放映", exact:true }).click();
    await button("从头播放").click();
    const playing = page.locator(".presentation-playback__slide");
    await expect(playing.locator("[data-legend] text")).toHaveText(["预算","实际:净额"]);
    await info.attach("show-legend.png",{body: await page.screenshot(),contentType:"image/png"});
    await page.keyboard.press("Escape");
    const before = await snapshot();
    expect(before.model.slides).toHaveLength(4);
    const response = await request.get(api + id + "/export/pptx");
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    const download = page.waitForEvent("download");
    await page.getByRole("link", { name: "下载 PPTX" }).click();
    expect(response.ok()).toBeTruthy();
    expect(response.headers()["x-pptx-losses"]).toBeFalsy();
    const path = await (await download).path();
    const file = {name:"chart-data.pptx",mimeType:"application/vnd.openxmlformats-officedocument.presentationml.presentation",buffer:await readFile(path)};
    await info.attach(file.name,{body:file.buffer,contentType:file.mimeType});
    expect(await snapshot()).toEqual(before);
    const imported = await request.post(api + "import",{multipart:{file}});
    expect(imported.status(),await imported.text()).toBe(201);
    const artifactId=(await imported.json()).id;
    const restored = async () => (await (await request.get(api+artifactId+"/snapshot")).json()).artifact.payload.data as PresentationDeck;
    try {
      expect(chartData(await restored())).toEqual(chartData(before.model));
      await page.goto("/?doc="+artifactId);
      await stage.getByRole("button", {name: /^图表/}).click();
      await edit.click();
      await expect(categories).toHaveValue('"东,南", 华北, 西部');
      await series.fill("预算: 0, 3, 2\n实际:净额: -8, 0, 10");
      await apply.click();
      await expect.poll(async () => (await restored()).slides[0]!.nodes[0]!.kind).toMatchObject({
        type:"chart",data:{spec:{series:[{values:[0,3,2]},{values:[-8,0,10]}]}},
      });
      await page.reload();
      await stage.getByRole("button", {name: /^图表/}).click();
      await edit.click();
      await expect(series).toHaveValue("预算: 0, 3, 2\n实际:净额: -8, 0, 10");
    } finally { await deleteFixture(request, { artifactId, revision: 1 }); }
  } finally { await remove(); }
});
