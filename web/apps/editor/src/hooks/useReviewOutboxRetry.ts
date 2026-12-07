import { useEffect, useRef } from "react";

/** The review outbox owns its transport lifecycle independently of Artifact saves. */
export function useReviewOutboxRetry(retry: () => void): void {
  const retryRef = useRef(retry);
  retryRef.current = retry;
  useEffect(() => {
    const run = () => retryRef.current();
    run();
    window.addEventListener("online", run);
    const timer = window.setInterval(run, 5_000);
    return () => { window.removeEventListener("online", run); window.clearInterval(timer); };
  }, []);
}
