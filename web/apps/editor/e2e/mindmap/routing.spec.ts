import { expect, test } from "@playwright/test";
import { checkTree } from "../support/mindmapRouting.js";
import { insertFixture } from "../support/insertFixture.js";

const outline = `# 2026 年度研发规划
## 核心引擎
- Rust 规范数据模型
  - 分支主题
- WASM 增量布局投影
  - 分支主题
## 产品体验
- 思维导图大纲模式
  - 分支主题
- 多格式无损导入导出
## 质量保障
- 自动化单测全覆盖
- 真机浏览器端到端验收
## 分支主题
## 分支主题`;

test("多层研发规划的所有分支从正确边缘连接，缩放、镜像和组织图保持对齐",async({page,request},info)=>{
  const map=await insertFixture(request,page,"mindmap");
  try {
    await map.button("Markdown转导图").click();
    await page.getByLabel("Markdown 导图文本").fill(outline);
    const original=await map.commit(()=>map.button("生成思维导图").click());
    expect(original.nodes).toHaveLength(15);
    await expect(page.locator(".mindmap-node--branch")).toHaveCount(5);
    await map.button("适合画布").click();
    await page.mouse.move(0,0);
    await page.locator(".mindmap-viewport").screenshot({path:info.outputPath("planning.png")});
    await checkTree(page,original);
    await map.button("缩小").click();
    await checkTree(page,original);
    await page.reload();
    await checkTree(page,original);
    const engine=page.locator(".mindmap-node--branch").filter({hasText:"核心引擎"});
    await engine.click();
    const collapsed=await map.commit(()=>engine.getByRole("button",{name:"折叠分支"}).click());
    await checkTree(page,collapsed);
    await map.commit(()=>engine.getByRole("button",{name:"展开分支"}).click());
    await checkTree(page,original);
    for (const label of ["左侧分布","左右分布","组织结构","右侧分布"]) {
      await map.button("结构").click();
      const model=await map.commit(()=>map.button(label).click());
      await expect(map.button("结构")).toContainText(label);
      await map.button("适合画布").click();
      await checkTree(page,model);
      if(label==="组织结构") {
        if(!await page.locator(".mm-inspector-shell").isVisible()) await map.button("格式").click();
        await page.getByRole("tab",{name:"画布"}).click();
        await page.getByLabel("连线",{exact:true}).click();
        const curved=await map.commit(()=>page.getByRole("option",{name:"平滑曲线"}).click());
        await expect(page.locator(".mindmap-link").first()).toHaveAttribute("d",/ C /);
        await checkTree(page,curved);
        await map.button("视图导航").click();
        await expect(page.locator(".mindmap-minimap__link")).toHaveCount(14);
        const geometry=(selector:string)=>page.locator(selector).evaluateAll(paths=>paths.map(p=>p.getAttribute("d")));
        expect(await geometry(".mindmap-minimap__link")).toEqual(await geometry(".mindmap-link"));
        await map.button("视图导航").click();
      }
    }
  } finally {await map.remove();}
});
