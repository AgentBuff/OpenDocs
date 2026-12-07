import type { SnapshotEnvelope } from "@open-office/schema/artifact";
import type { SemanticCommandInput } from "@open-office/sdk";
import { spreadsheetCommandScopes } from "../spreadsheet/spreadsheetConflictScopes.js";

/** Read-only conflict witnesses. Unknown/structural commands deliberately use the whole model. */
export function artifactCommandScopes(snapshot: SnapshotEnvelope, commands: readonly SemanticCommandInput[]): Record<string, unknown> {
  if (snapshot.artifact.payload.kind === "spreadsheet") return spreadsheetCommandScopes(snapshot, commands);
  const data = snapshot.artifact.payload;
  const result: Record<string, unknown> = {};
  for (const command of commands) {
    const payload = command.payload as Record<string, unknown>;
    const type = String(payload.type ?? "");
    if (data.kind === "whiteboard") {
      if (type === "updateElement") {
        const id = String(payload.elementId);
        result[`对象:${id}`] = data.data.elements.find(element => element.id === id) ?? null;
      } else if (["setCamera", "panCamera", "zoomCamera"].includes(type)) {
        result["白板视图"] = data.data.camera;
      } else result["白板结构"] = data.data;
    } else if (data.kind === "presentation") {
      const nodeId = typeof payload.nodeId === "string" ? payload.nodeId : null;
      const nodeIds = Array.isArray(payload.nodeIds) ? payload.nodeIds.filter((id): id is string => typeof id === "string") : nodeId ? [nodeId] : [];
      if (nodeIds.length && !["insertNode", "deleteNode", "moveNode", "reorderNode", "groupNodes", "ungroupNodes"].includes(type)) {
        for (const id of nodeIds) {
          const slide = data.data.slides.find(item => typeof payload.slideId === "string" ? item.id === payload.slideId : item.nodes.some(node => node.id === id));
          result[`对象:${slide?.id ?? String(payload.slideId ?? "")}:${id}`] = slide ? { slideId: slide.id, node: slide.nodes.find(node => node.id === id) ?? null } : null;
        }
      } else if (type === "setPageSpec") result["页面设置"] = data.data.pageSpec;
      else result["演示结构"] = data.data;
    } else if (data.kind === "mindmap") {
      if (["replaceNodeText", "patchNodeTextRange", "setNodeStyle", "setNodeSupplement", "setNodeCollapsed"].includes(type)) {
        const id = String(payload.nodeId);
        result[`主题:${id}`] = data.data.nodes.find(node => node.id === id) ?? null;
      } else if (["updateEdge", "setEdgeStyle"].includes(type)) {
        const id = String(payload.edgeId);
        result[`关系线:${id}`] = data.data.edges.find(edge => edge.id === id) ?? null;
      } else if (type === "setSettings") result["脑图设置"] = data.data.settings;
      else result["脑图结构"] = data.data;
    } else result["文档"] = data.data;
  }
  return result;
}
