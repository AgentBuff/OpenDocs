import wordArt from "../../../../../../shared/document-word-art.json" with { type: "json" };
export const artPresets = wordArt;
export const artById = new Map(artPresets.map((p) => [p.id, p]));
import catalog from "../../../../../../shared/document-shapes.json" with { type: "json" };

// Unit geometry only. Paths never come from the document or an input field.
export interface Shape {
  id: string;
  name: string;
  path: string;
  detail?: string;
  // Nominal aspect ratio for a newly inserted shape.
  ratio: number;
}
export const shapeGroups: { title: string; items: Shape[] }[] =
  catalog.shapeGroups;
export const familiarShapes: Shape[] = catalog.familiarShapes;
export const shapeById = new Map(
  [...familiarShapes, ...shapeGroups.flatMap((g) => g.items)].map((item) => [
    item.id,
    item,
  ]),
);
