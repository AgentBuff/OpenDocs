// A download-only OPC writer. Conversion never creates a live artifact or
// changes the source model. Imported files still pass through the server parsers.
import { strToU8, zipSync, type Zippable } from "fflate";
import { xml } from "../runtime/exportXml.js";
import type { OfficeFormat } from "./officeLayout.js";

export const relNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const artNS = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const emu = (pt: number) => Math.round(pt * 12700);
export { xml };
export const officeMime = {
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
};
export type Relationship = [type: string, target: string];
const header = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
export class Package {
  private files: Zippable = {};
  private types = "";
  part(path: string, body: string, type?: string) {
    this.files[path] = strToU8(header + body);
    if (type)
      this.types += `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.${type}+xml"/>`;
  }
  png(path: string, bytes: Uint8Array) {
    this.files[path] = [bytes, { level: 0 }];
  }
  rels(path: string, links: Relationship[]) {
    const cut = path.lastIndexOf("/") + 1;
    this.part(
      path.slice(0, cut) + "_rels/" + path.slice(cut) + ".rels",
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links.map(([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${relNS}/${type}" Target="${target}"/>`).join("")}</Relationships>`,
    );
  }
  finish(path: string, format: OfficeFormat) {
    this.rels("", [["officeDocument", path]]);
    this.part(
      "[Content_Types].xml",
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${this.types}</Types>`,
    );
    return new Blob([new Uint8Array(zipSync(this.files, { level: 4 }))], { type: officeMime[format] });
  }
}
