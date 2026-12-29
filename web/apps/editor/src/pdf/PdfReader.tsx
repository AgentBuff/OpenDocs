import { lazy, Suspense } from "react";
import type { useWhiteboardReviews } from "../whiteboard/WhiteboardReviews.js";

export interface PdfProps {
  id: string;
  title: string;
  pages: number;
  previewOnly?: boolean;
  role: "owner" | "editor" | "viewer";
  onBack: () => void;
  onAccessChange?: () => void;
  reviews: ReturnType<typeof useWhiteboardReviews>;
}
const Studio = lazy(() => import("./PdfStudio.js"));
export function PdfReader(props: PdfProps) {
  return (
    <Suspense fallback={<main role="status">正在打开 PDF…</main>}>
      <Studio key={props.id} {...props} />
    </Suspense>
  );
}
