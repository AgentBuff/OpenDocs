import {test,expect} from "@playwright/test";
import {setup} from "../support/formattedDocument.js";
import {checkedControl} from "../support/toolbarChecks.js";

test("相邻形状组合后移动、撤销、重开与解除组合", async ({page,request})=>{
  test.setTimeout(60000);
  const doc = await setup(page,request);
  try {
    await doc.body.click();
    await page.getByRole("tab",{name:"插入",exact:true}).click();
    for (const name of ["矩形","圆角矩形"]) {
      await page.getByRole("button",{name:"形状",exact:true}).click();
      const menu = page.getByRole("menu",{name:"插入形状",exact:true});
      await doc.transact(()=>menu.getByRole("menuitem",{name,exact:true}).first().click());
    }
    const shape = page.getByRole("group",{name:"形状图形块",exact:true}).first();
    await shape.focus();
    const before = await doc.read();
    const ids = before.model.root.filter(id=>before.model.blocks.find(b=>b.id===id)?.data.type==="extension");
    expect(ids).toHaveLength(2);
    expect(before.model.root.indexOf(ids[1])).toBe(before.model.root.indexOf(ids[0])+1);
    const grouped = await doc.transact(()=>shape.getByRole("button",{name:"与下一形状组合"}).click());
    for (const id of ids) expect(grouped.model.blocks.find(b=>b.id===id)?.data).toMatchObject({data:{raw:{groupMembers:ids}}});
    checkedControl("文档","形状格式","与下一形状组合");
    await page.reload();
    await shape.focus();
    await expect(shape.getByRole("button",{name:"解除组合"})).toBeVisible();
    const moved = await doc.transact(()=>shape.getByRole("button",{name:"移动形状"}).press("Alt+ArrowUp"));
    expect(moved.model.root.slice(0,2)).toEqual(ids);
    await page.getByRole("tab",{name:"开始",exact:true}).click();
    expect((await doc.transact(()=>doc.button("撤销").click())).model).toEqual(grouped.model);
    await shape.focus();
    const split = await doc.transact(()=>shape.getByRole("button",{name:"解除组合"}).click());
    expect(split.model).toEqual(before.model);
    await shape.focus();
    const links = shape.getByRole("button",{name:"链接动作"});
    await links.click();
    const input = shape.getByLabel("形状链接地址");
    await input.fill("javascript:void(0)");
    await expect(shape.getByRole("button",{name:"应用链接"})).toBeDisabled();
    await input.fill("https://example.org/guide");
    await doc.transact(()=>shape.getByRole("button",{name:"应用链接"}).click());
    await page.reload();
    const link = shape.getByRole("link",{name:/example.org/});
    await expect(link).toHaveAttribute("href","https://example.org/guide");
    await expect(link).toHaveAttribute("rel","noopener noreferrer");
    await shape.focus();
    await links.click();
    await doc.transact(()=>shape.getByRole("button",{name:"删除链接"}).click());
    await expect(link).toHaveCount(0);
    checkedControl("文档","形状格式","链接动作");
  } finally { await doc.remove(); }
});
