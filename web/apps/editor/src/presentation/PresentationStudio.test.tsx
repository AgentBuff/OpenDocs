import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";

import { plainPresentationRichText, type PresentationV5Node } from "@open-office/schema";

import { SlideNode } from "./PresentationStudio.js";

const image: PresentationV5Node = {
  id: "image-1",
  name: "产品封面",
  altText: "产品封面",
  parentId: null,
  orderKey: "a",
  layoutPlaceholderId: null,
  transform: { x: 0, y: 0, width: 320_000, height: 180_000, rotation: 0 },
  visible: true,
  locked: false,
  opacity: 1,
  kind: {
    type: "image",
    data: {
      assetId: "asset-current",
      originalAssetId: "asset-original",
      crop: { top: 0.1, right: 0.2, bottom: 0.1, left: 0.2 },
      flipH: true,
      flipV: false,
      caption: "产品封面",
    },
  },
};

const table: PresentationV5Node = {
  ...image,
  id: "table-1",
  name: "数据表格",
  kind: {
    type: "table",
    data: {
      rows: 2,
      columns: 2,
      cells: [
        { row: 0, column: 0, rowSpan: 1, columnSpan: 1, content: plainPresentationRichText("A1"), style: { fill: { type: "none" }, horizontalAlign: "left", verticalAlign: "middle" } },
        { row: 0, column: 1, rowSpan: 1, columnSpan: 1, content: plainPresentationRichText("B1"), style: { fill: { type: "none" }, horizontalAlign: "left", verticalAlign: "middle" } },
        { row: 1, column: 0, rowSpan: 1, columnSpan: 1, content: plainPresentationRichText("A2"), style: { fill: { type: "none" }, horizontalAlign: "left", verticalAlign: "middle" } },
        { row: 1, column: 1, rowSpan: 1, columnSpan: 1, content: plainPresentationRichText("B2"), style: { fill: { type: "none" }, horizontalAlign: "left", verticalAlign: "middle" } },
      ],
    },
  },
};

describe("PresentationStudio node rendering smoke", () => {
  it("keeps image rendering on the immutable asset endpoint and exposes selection feedback", () => {
    const html = renderToStaticMarkup(
      <SlideNode
        artifactId="presentation-1"
        node={image}
        transform={image.transform}
        scale={1}
        editing={false}
        adornments={[{
          kind: "outline",
          node: { slideId: "slide-1", nodeId: "image-1" },
          bounds: image.transform,
          handles: ["southEast"],
        }]}
        unsupportedReason={null}
        onSelect={() => undefined}
        onEdit={() => undefined}
        onPointerDown={() => undefined}
        onTextSave={() => true}
        onTextCancel={() => undefined}
      />,
    );

    expect(html).toContain("presentation-studio__node--hit-target is-selected");
    expect(html).toContain('data-node-id="image-1"');
    expect(html).toContain('src="/api/artifacts/presentation-1/assets/asset-current"');
    expect(html).toContain('aria-label="从右下角调整对象大小"');
    expect(html).toContain('alt="产品封面"');
    expect(html).toContain("scale(-1, 1)");
  });

  it("does not show a resize control for an unselected image", () => {
    const html = renderToStaticMarkup(
      <SlideNode
        artifactId="presentation-1"
        node={image}
        transform={image.transform}
        scale={1}
        editing={false}
        adornments={[]}
        unsupportedReason={null}
        onSelect={() => undefined}
        onEdit={() => undefined}
        onPointerDown={() => undefined}
        onTextSave={() => true}
        onTextCancel={() => undefined}
      />,
    );
    expect(html).not.toContain('aria-label="调整对象大小"');
    expect(html).not.toContain("is-selected");
  });

  it("projects a selected table range as accessible cells without storing selection in the node", () => {
    const html = renderToStaticMarkup(
      <SlideNode
        artifactId="presentation-1"
        node={table}
        transform={table.transform}
        scale={1}
        editing={false}
        adornments={[]}
        unsupportedReason={null}
        tableSelection={{ nodeId: "table-1", anchor: { row: 0, column: 0 }, focus: { row: 0, column: 1 } }}
        onSelect={() => undefined}
        onEdit={() => undefined}
        onPointerDown={() => undefined}
        onTableCellSelect={() => undefined}
        onTextSave={() => true}
        onTextCancel={() => undefined}
      />,
    );

    expect(html).toContain('role="gridcell"');
    expect(html).toContain('aria-label="第 1 行，第 1 列"');
    expect(html.match(/is-grid-selected/g)).toHaveLength(2);
    expect(table.kind.type === "table" && table.kind.data.cells).toHaveLength(4);
  });
});
