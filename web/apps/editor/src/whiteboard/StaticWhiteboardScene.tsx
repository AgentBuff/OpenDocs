import {paperFirst} from "./diagram.js";
import { topicParents } from "./WhiteboardTopics.js";
import { CardTargets } from "./WhiteboardCards.js";
import type { SceneElement } from "@open-office/schema/artifact";
import { api } from "../api.js";
import { WhiteboardElementItem, WhiteboardVectorLayer } from "./WhiteboardElements.js";

const noop = () => {};

export function StaticWhiteboardScene({ id, elements }: { id: string; elements: readonly SceneElement[] }) {
  const parents = topicParents(elements);
  const render = (element: SceneElement) => <WhiteboardElementItem key={element.id} element={element} transform={element.transform}
    readOnly topicRoot={!parents.has(element.id)} selected={false} editing={false} assetUrl={aid => api.assetUrl(id, aid)} draftText=""
    onDraftTextChange={noop} onCommitText={noop} onCancelText={noop} onStartEdit={noop} onTableCellChange={noop}
    onPointerDown={noop} onResizePointerDown={noop} onContextMenu={noop} onToggleCommentResolve={noop} />;
  return <CardTargets elements={elements}>
    {elements.filter(el => el.typeId === "whiteboard.frame").sort(paperFirst).map(render)}
    <WhiteboardVectorLayer markerPrefix="wb-revision" elements={elements} elementsById={new Map(elements.map(el => [el.id, el]))}
      previewMap={new Map()} selectedIds={new Set()} draftPath={null} draftConnector={null}
      onSelectConnector={noop} onSelectPath={noop} />
    {elements.filter(el => !["whiteboard.frame", "whiteboard.connector", "whiteboard.path"].includes(el.typeId)).map(render)}
  </CardTargets>;
}
