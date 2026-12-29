import {useEffect, useLayoutEffect, useState} from "react";
import { useDirectoryVerification, watchFileAccess } from "../runtime/fileAccessUpdates.js";
import {api, ApiRequestError} from "../api.js";

export type FileAccess = Awaited<ReturnType<typeof api.documentAccess>>;

export function useWatermarkGuard(forced:boolean, setNotice:(message:string)=>void, embedded = false) {
  useLayoutEffect(() => {
    if (!forced) return;
    const root = document.documentElement;
    root.dataset.enforcedWatermark = "true";
    const warn = () => setNotice(embedded ? "组织要求保留账号水印，内嵌窗口暂不支持下载和打印。" : "组织要求保留账号水印，请下载水印 PDF 后打印。");
    const guard = (event: MouseEvent | KeyboardEvent) => {
      if (event instanceof KeyboardEvent) {
        if (!(event.ctrlKey || event.metaKey) || event.key.toLowerCase() !== "p") return;
      } else if (!(event.target instanceof Element && event.target.closest("a[download]"))) return;
      event.stopImmediatePropagation();
      event.preventDefault();
      warn();
    };
    window.addEventListener("click", guard, true);
    window.addEventListener("keydown", guard, true);
    window.addEventListener("docs-watermark-required", warn);
    return () => {
      delete root.dataset.enforcedWatermark;
      window.removeEventListener("click", guard, true);
      window.removeEventListener("keydown", guard, true);
      window.removeEventListener("docs-watermark-required", warn);
    };
  }, [forced,setNotice,embedded]);
}

export function useWindowAccess(id:string) {
  const verified = useDirectoryVerification();
  const [access, setAccess] = useState<FileAccess>();
  const [failed, setFailed] = useState(false);
  const [attempt, retry] = useState(0);
  useEffect(() => {
    let sequence = 0;
    const read = (generation: number) => {
      const token = ++sequence;
      return api.documentAccess(id).then(value => {
        if (token !== sequence) return;
        setAccess(value);
        verified(generation);
        setFailed(false);
      }).catch(reason => {
        if (token !== sequence) return;
        if (reason instanceof ApiRequestError && [401,403,404].includes(reason.status)) { setAccess(undefined); verified(generation); }
        setFailed(true);
      });
    };
    const stop = watchFileAccess(id, read);
    return () => { ++sequence; stop(); };
  }, [id,attempt]);
  return {access,failed,recheck:() => {setFailed(false); retry(n => n + 1);}};
}
