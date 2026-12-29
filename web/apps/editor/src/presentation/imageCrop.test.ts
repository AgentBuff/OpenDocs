import { describe, expect, it } from "vitest";
import { adjustCrop, emptyCrop, mirrored, reframed, type SlideImage } from "./imageCrop.js";

const source: SlideImage = { assetId:"test", crop:emptyCrop, flipH:false, flipV:false, caption:null, originalAssetId:null };
const frame = { x:100_000, y:200_000, width:400_000, height:200_000, rotation:0 };
describe("non-destructive slide picture edits",()=>{
  it("preserves the visible edges after a flip, another crop, and restore",()=>{
    const first = {...source, flipH:true, crop:{...emptyCrop,left:.25}};
    const second = {...first, crop:{...first.crop,right:.125}};
    const rightTrim = reframed(frame,source,first);
    expect(rightTrim).toEqual({...frame,width:300_000});
    const twoTrims = reframed(rightTrim,first,second);
    expect(twoTrims).toEqual({...frame,width:250_000,x:150_000});
    expect(reframed(twoTrims,second,source)).toEqual(frame);
    expect(reframed(rightTrim,first,{...first,flipH:false})).toBe(rightTrim);
  });
  it("keeps the opposite edge fixed in rotated slide coordinates",()=>{
    const rotated = {...frame,rotation:90};
    const cut={...source,crop:{...emptyCrop,left:.25}};
    const after=reframed(rotated,source,cut);
    expect(after).toEqual({...rotated,x:150_000,y:250_000,width:300_000});
    expect(reframed(after,cut,source)).toEqual(rotated);
  });
  it("never moves the selection outside the source or reverses a handle",()=>{
    const c={left:.25,right:.125,top:.25,bottom:.125};
    expect(mirrored(mirrored(c,true,true),true,true)).toEqual(c);
    expect(adjustCrop(c,"move",-2,2)).toEqual({left:0,top:.375,right:.375,bottom:0});
    const end=adjustCrop(c,"nw",2,-1);
    expect(end.left+end.right).toBeCloseTo(.99);
    expect(end.top).toBe(0);
  });
});
