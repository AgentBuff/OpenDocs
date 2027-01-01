import { expect, type Page } from "@playwright/test";
import type { MindmapModel } from "@open-office/schema/artifact";

// Compare the actual SVG endpoints to the rendered node borders in screen pixels.
// A single tall branch used to flip the outer routes onto the wrong axis.
export async function checkTree(page: Page, model: MindmapModel) {
  const nodes = new Map(model.nodes.map(n=>[n.id,n]));
  const edges = model.nodes.flatMap(n=>{
    for(let id=n.parentId;id;id=nodes.get(id)!.parentId) if (nodes.get(id)!.collapsed) return [];
    return n.parentId ? [{from:n.parentId,to:n.id}] : [];
  });
  await expect(page.locator(".mindmap-node")).toHaveCount(edges.length+1);
  await expect(page.locator(".mindmap-link")).toHaveCount(edges.length);
  await expect.poll(()=>page.evaluate(({edges,vertical})=>{
    const boxes = new Map(Array.from(document.querySelectorAll<HTMLElement>(".mindmap-node"),
      node=>[node.dataset.nodeId,node.getBoundingClientRect()]));
    const problems:string[]=[];
    const lines = Array.from(document.querySelectorAll<SVGPathElement>(".mindmap-link"),path=>{
      const matrix=path.getScreenCTM()!;
      const at=(offset:number)=>path.getPointAtLength(offset).matrixTransform(matrix);
      const length = path.getTotalLength();
      for (let offset=2;offset<length;offset+=2) {
        const {x,y}=at(offset);
        for(const [id,box] of boxes) {
          if(x>box.left+1 && x<box.right-1 && y>box.top+1 && y<box.bottom-1) {
            problems.push("连线穿入主题 "+id);
            return [at(0),at(length)] as const;
          }
        }
      }
      return [at(0),at(length)] as const;
    });
    const near=(p:DOMPoint,x:number,y:number)=>Math.hypot(p.x-x,p.y-y)<1;
    for (const {from,to} of edges) {
      const a=boxes.get(from)!, b=boxes.get(to)!;
      const right=b.left>a.left;
      const match=lines.findIndex(([start,end])=>vertical
        ? near(start,a.left+a.width/2,a.bottom) && near(end,b.left+b.width/2,b.top)
        : near(start,right?a.right:a.left,a.top+a.height/2) && near(end,right?b.left:b.right,b.top+b.height/2));
      if (match<0) problems.push(from+" → "+to);
      else lines.splice(match,1);
    }
    return problems;
  },{edges,vertical:model.settings.layout==="organization"}),{timeout:4000}).toEqual([]);
}
