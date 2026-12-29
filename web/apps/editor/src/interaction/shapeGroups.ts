import type { DocumentCommand, DocumentModel } from "@open-office/schema/artifact";
import { shapeOffset, shapeSettings, type ShapePatch } from "../blocks/shapes/shapeView.js";

// A group names the exact consecutive root frames in reading order. Copying a
// frame, splitting a section or deleting a member cannot bind a different frame.
export function shapeGroups(model: DocumentModel) {
  const byId = new Map(model.blocks.map(block => [block.id,block]));
  const {root,pageSemantics:{sections}} = model;
  const sectionsAt = new Map(sections.map((section,i)=>[section.startBlockId,i]));
  const section = (id:string) => {
    for (let i = root.indexOf(id); i >= 0; i--) {
      const n = sectionsAt.get(root[i]!);
      if (n !== undefined) return n;
    }
    return -1;
  };
  function frame(id:string) {
    const data = byId.get(id)?.data;
    return data?.type === "extension" && data.data.typeId === "oo.shape" ? shapeSettings(data.data.raw) : undefined;
  }
  function members(id:string):string[] {
    const ids = frame(id)?.raw.groupMembers;
    if (!Array.isArray(ids) || ids.length < 2 || ids.length > 32 || !ids.includes(id)) return [id];
    const first = root.indexOf(ids[0]);
    if (first < 0) return [id];
    for (const [index,member] of ids.entries()) {
      if (member !== root[first+index] || (index && sectionsAt.has(member))) return [id];
      const others = frame(member)?.raw.groupMembers;
      if (!Array.isArray(others) || others.length !== ids.length || !others.every((s,i)=>s===ids[i])) return [id];
    }
    return ids;
  }
  function patch(id:string, changes:Record<string,unknown>): DocumentCommand {
    const raw = {...frame(id)!.raw,...changes};
    if (!raw.groupMembers) delete raw.groupMembers;
    return {type:"setExtensionData",blockId:id,data:{typeId:"oo.shape",raw}};
  }
  function group(id:string, split:boolean):DocumentCommand[] {
    const ids = members(id);
    if (!frame(id) || !root.includes(id)) return [];
    if (split) return ids.map(member=>patch(member,{groupMembers:null}));
    const next = root[root.indexOf(ids.at(-1)!)+1];
    if (!next || !frame(next) || sectionsAt.has(next)) return [];
    const added = members(next);
    const all = [...ids,...added];
    if (added[0] !== next || all.length > 32 || all.some(key=>frame(key)?.wrapSide !== "none" || frame(key)?.floating)) return [];
    return all.map(key=>patch(key,{groupMembers:all}));
  }
  function adjacent(id:string, delta:number) {
    const ids = members(id);
    return root[root.indexOf(delta>0 ? ids.at(-1)! : ids[0]!) + delta];
  }
  function move(id:string, change:ShapePatch, drop?:{id:string;after:boolean}):DocumentCommand[] | null {
    const ids = members(id);
    const current = frame(id)!;
    if (ids.length === 1) return null;
    const commands: DocumentCommand[] = [];
    if (drop && !ids.includes(drop.id)) {
      if (!root.includes(drop.id) || section(id) !== section(drop.id)) throw new Error("请先拆组再跨节移动。");
      const target = members(drop.id);
      const from = root.indexOf(ids[0]!);
      const to = root.indexOf(target[0]!) + (drop.after ? target.length : 0);
      const dest = to > from ? to-ids.length : to;
      if (dest !== from) {
        // Moving down consumes the first member repeatedly. Moving up inserts
        // each member immediately after the previous one.
        ids.forEach((blockId,i)=>commands.push({type:"moveBlock",blockId,parentId:null,
          index:dest > from ? dest+ids.length-1 : dest+i}));
        const number = sectionsAt.get(root[Math.min(from,dest)]!);
        if (number !== undefined) commands.push({type:"upsertSection",index:number,section:{
          ...sections[number]!,startBlockId: dest < from ? ids[0]! : root[from+ids.length]!,
        }});
      }
    }
    if (change.offsetX !== undefined || change.offsetY !== undefined) {
      const dx = (change.offsetX ?? current.offsetX)-current.offsetX;
      const dy = (change.offsetY ?? current.offsetY)-current.offsetY;
      for (const member of ids) {
        const old = frame(member)!;
        const updates: ShapePatch = {};
        if (dx || change.align) {
          updates.offsetX = shapeOffset(old.offsetX+dx);
          updates.align = "left";
        }
        if (member === ids[0] && dy) updates.offsetY = shapeOffset(old.offsetY+dy);
        if (Object.keys(updates).length) commands.push(patch(member,updates));
      }
    }
    return commands;
  }
  return {members,group,adjacent,move};
}
