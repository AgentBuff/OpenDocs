import { expect, it } from "vitest";
import type { DocumentModel, DocumentSection } from "@open-office/schema/artifact";
import { spanColumnCommands } from "../src/runtime/spanColumns.js";
import { dividerSegments } from "../src/runtime/editablePages.js";

const make = (sections: DocumentSection[]) => ({
  root:["a","b","c","d"],
  blocks:["a","b","c","d","nested"].map(id => ({id, kind:{type:id === "a" ? "paragraph" : "image"}})),
  pageSemantics:{appearance:{columns:"two"}, sections},
}) as unknown as DocumentModel;
const section: DocumentSection = {
  id:"s1", startBlockId:"a", columns:"left", pageSetup:null,
  header:{default:{segments:[{type:"pageCount"}]},firstPage:null,evenPages:null}, footer:null, pageNumbering:{format:"decimal",startAt:7},
};
const next: DocumentSection = {...section, id:"s2", startBlockId:"d", breakType:"nextPage"};

it("preserves a page-number restart and the user's next section without duplicating it", () => {
  const model = make([section,next]);
  const copy = structuredClone(model);
  expect(spanColumnCommands(model,"c",()=>"mid")).toEqual([{
    type:"upsertSection",index:1,section:{
      ...section,id:"mid",startBlockId:"c",columns:"single",breakType:"continuous",pageNumbering:null,
    },
  }]);
  expect(model).toEqual(copy);
});

it("preserves the existing section at a leading graphic and resumes its layout afterwards", () => {
  const start = {...next,startBlockId:"b"};
  expect(spanColumnCommands(make([section,start]),"b",()=>"tail")).toEqual([
    {type:"upsertSection",index:1,section:{...start,columns:"single"}},
    {type:"upsertSection",index:2,section:{...start,id:"tail",startBlockId:"c",breakType:"continuous",pageNumbering:null}},
  ]);
});

it("does not create sections inside a group or override a forced column break", () => {
  const model = make([section,{...next,breakType:"nextColumn"}]);
  for (const id of ["nested","missing","a","d"]) expect(spanColumnCommands(model,id,()=>"new")).toEqual([]);
  expect(spanColumnCommands(make([{...section,columns:"single"}]),"b",()=>"new")).toEqual([]);
});

it("cuts custom separator lines only on the physical page occupied by a full-width graphic", () => {
  const gaps = [{page:0,top:0,bottom:10},{page:1,top:40,bottom:80},{page:1,top:80,bottom:95}];
  expect(dividerSegments(gaps,1,110)).toEqual([{top:0,height:40},{top:95,height:15}]);
  expect(dividerSegments(gaps,2,110)).toEqual([{top:0,height:110}]);
});
