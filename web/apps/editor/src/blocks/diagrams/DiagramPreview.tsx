import type { ReactNode } from "react";
import { useDiagramPreview } from "../../hooks/useDiagramPreview.js";
import { readDiagram } from "./diagramLink.js";
import "./preview.css";

type Target = NonNullable<ReturnType<typeof readDiagram>>;
type Props = { href: string; children?: ReactNode };
export function DiagramPreview({ href, children }: Props) {
  const target = readDiagram(href);
  return target ? (
    <SourcePreview key={href} target={target} href={href}>
      {children}
    </SourcePreview>
  ) : null;
}
function SourcePreview({ href, target, children }: Props & { target: Target }) {
  const { name } = target;
  const { container, preview, message, onError, refresh } =
    useDiagramPreview(target);
  return (
    <div
      className="linked-diagram"
      role="group"
      aria-label={name + "预览"}
      ref={container}
      contentEditable={false}
    >
      {preview ? (
        <a href={href} target="_blank" rel="noopener noreferrer">
          <img src={preview} alt={name} draggable={false} onError={onError} />
        </a>
      ) : (
        <span role="status">{message}</span>
      )}
      <div>
        <a href={href} target="_blank" rel="noopener noreferrer">
          打开源文件 ↗
        </a>
        <button type="button" onClick={refresh}>
          刷新图示
        </button>
        {children}
      </div>
    </div>
  );
}
