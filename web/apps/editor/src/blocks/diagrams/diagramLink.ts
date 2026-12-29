export type DiagramKind = "mindmap" | "whiteboard";
export const diagramNames = {
  mindmap: "思维导图",
  whiteboard: "流程图",
} as const;

// Store just a normal, portable artifact link. Source content and permissions
// remain on the original scene, never copied into the parent snapshot.
export function diagramLink(id: string, kind: DiagramKind) {
  const url = new URL("/", location.origin);
  url.search = new URLSearchParams({
    doc: id,
    shared: "1",
    diagram: kind,
  }).toString();
  return url.href;
}
export function readDiagram(href: string) {
  if (!href.includes("diagram=")) return null;
  try {
    const url = new URL(href);
    const kind = url.searchParams.get("diagram");
    const id = url.searchParams.get("doc");
    if (
      url.origin !== location.origin ||
      url.pathname !== "/" ||
      url.username ||
      url.password ||
      (kind !== "mindmap" && kind !== "whiteboard") ||
      !id ||
      !/^[-a-zA-Z0-9_]{1,128}$/.test(id) ||
      url.href !== diagramLink(id, kind)
    )
      return null;
    return { kind, id, name: diagramNames[kind] };
  } catch {
    return null;
  }
}
