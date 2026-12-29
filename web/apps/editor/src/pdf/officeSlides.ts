import { artNS, emu, Package, relNS, xml, type Relationship } from "./officePackage.js";
import type { PdfPageOutput } from "./officeLayout.js";

const xmlns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="${artNS}" xmlns:r="${relNS}"`;
const tree = (items: string) =>
  `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${items}</p:spTree>`;
const colorMap = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";
function geometry(x: number, y: number, w: number, h: number, turn = 0) {
  if (turn) {
    // DrawingML rotates about the shape centre, PDF about the baseline origin.
    const angle = turn * Math.PI / 2;
    const a = w / 2, b = h / 2 - h / 1.25;
    x += (Math.cos(angle) - 1) * a - Math.sin(angle) * b;
    y += Math.sin(angle) * a + (Math.cos(angle) - 1) * b;
  }
  const rotation = turn ? ` rot="${turn * 5400000}"` : "";
  return `<a:xfrm${rotation}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`;
}
function template(pkg: Package) {
  // Blank layout and explicit run styles, as in oo-pptx. There are no inherited
  // shape effects, fills or theme fonts to resolve when the file is imported.
  const master = "ppt/slideMasters/slideMaster1.xml";
  pkg.part(
    master,
    `<p:sldMaster ${xmlns}><p:cSld>${tree("")}</p:cSld>
 <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
 <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
    "presentationml.slideMaster",
  );
  pkg.rels(master, [["slideLayout", "../slideLayouts/slideLayout1.xml"]]);
  const layout = "ppt/slideLayouts/slideLayout1.xml";
  pkg.part(
    layout,
    `<p:sldLayout ${xmlns} type="blank" preserve="1"><p:cSld name="空白">${tree("")}</p:cSld>${colorMap}</p:sldLayout>`,
    "presentationml.slideLayout",
  );
  pkg.rels(layout, [["slideMaster", "../slideMasters/slideMaster1.xml"]]);
}

export function writeSlides(pages: PdfPageOutput[]) {
  const pkg = new Package();
  template(pkg);
  const path = "ppt/presentation.xml";
  const links: Relationship[] = [["slideMaster", "slideMasters/slideMaster1.xml"]];
  const first = pages[0]!;
  const fit = Math.min(1, 4032 / Math.max(first.width, first.height));
  const w = Math.max(72, first.width * fit),
    h = Math.max(72, first.height * fit);
  const refs = pages
    .map(({ width, height, lines, background, number }, i) => {
      const scale = Math.min(w / width, h / height);
      const dx = (w - width * scale) / 2,
        dy = (h - height * scale) / 2;
      const part = `slides/slide${i + 1}.xml`;
      const rels: Relationship[] = [["slideLayout", "../slideLayouts/slideLayout1.xml"]];
      links.push(["slide", part]);
      let shapes = "";
      if (background) {
        pkg.png(`ppt/media/page${i + 1}.png`, background);
        rels.push(["image", `../media/page${i + 1}.png`]);
        shapes += `<p:pic><p:nvPicPr><p:cNvPr id="2" name="页面背景 ${number}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
     <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${geometry(dx, dy, width * scale, height * scale)}</p:spPr></p:pic>`;
      }
      let id = 3;
      for (const line of lines)
        for (const item of line) {
          const size = Math.max(1, item.size * scale);
          const x = dx + item.x * scale,
            y = Math.max(0, dy + item.y * scale - size);
          const family = /[\u3000-\u9fff]/u.test(item.text) ? "Microsoft YaHei" : "Arial";
          const boxWidth = Math.max(1, Math.min(item.turn ? Math.max(w, h) : w - x, item.width * scale * 1.06 + size * 0.4));
          shapes += `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="文字 ${id++}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
       <p:spPr>${geometry(x, y, boxWidth, size * 1.25, item.turn)}<a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
       <p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>
       <a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr sz="${Math.round(size * 100)}" b="${item.bold ? 1 : 0}" i="${item.italic ? 1 : 0}"><a:solidFill><a:srgbClr val="${item.color ?? "000000"}"/></a:solidFill><a:latin typeface="${family}"/><a:ea typeface="${family}"/></a:rPr><a:t>${xml(item.text)}</a:t></a:r></a:p></p:txBody></p:sp>`;
        }
      pkg.part(
        "ppt/" + part,
        `<p:sld ${xmlns}><p:cSld name="第 ${number} 页">${tree(shapes)}</p:cSld>${colorMap}</p:sld>`,
        "presentationml.slide",
      );
      pkg.rels("ppt/" + part, rels);
      return `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`;
    })
    .join("");
  pkg.part(
    path,
    `<p:presentation ${xmlns}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${refs}</p:sldIdLst><p:sldSz cx="${emu(w)}" cy="${emu(h)}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    "presentationml.presentation.main",
  );
  pkg.rels(path, links);
  return pkg.finish(path, "pptx");
}
