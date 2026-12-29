import { useEffect, useRef, useState } from "react";

export interface FrameSize { width: number; height: number }

export function WhiteboardFrameDialog({ initial, close, place }: {
  initial: FrameSize;
  close: () => void;
  place: (size: FrameSize) => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [width, setWidth] = useState(String(initial.width));
  const [height, setHeight] = useState(String(initial.height));
  const w = Number(width), h = Number(height);
  const valid = Number.isSafeInteger(w) && w >= 48 && Number.isSafeInteger(h) && h >= 32;
  useEffect(() => {
    const dialog = ref.current!;
    dialog.showModal();
    dialog.querySelector("input")?.select();
    return () => dialog.close();
  }, []);
  return <dialog ref={ref} className="wb-card-dialog" aria-label="自定义分区" onKeyDown={e => e.stopPropagation()}
    onCancel={e => { e.preventDefault(); close(); }}>
    <form onSubmit={e => { e.preventDefault(); if (valid) place({ width: w, height: h }); }}>
      <header><h2>自定义分区</h2><button type="button" aria-label="关闭" onClick={close}>×</button></header>
      <label>宽度（像素）<input type="number" min="48" required value={width} onChange={e => setWidth(e.target.value)} /></label>
      <label>高度（像素）<input type="number" min="32" required value={height} onChange={e => setHeight(e.target.value)} /></label>
      {valid ? <small>选择尺寸后，单击画布确定分区中心。</small>
        : <p role="alert">宽度至少为 48，高度至少为 32，请输入整数。</p>}
      <footer><button type="button" onClick={close}>取消</button>
        <button type="submit" className="is-primary" disabled={!valid}>在画布上放置</button></footer>
    </form>
  </dialog>;
}
