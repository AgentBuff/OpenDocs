import { useEffect, useState } from "react";
import { authFetch, getCurrentAccessToken } from "../auth/index.js";

function requiresAuthenticatedFetch(path: string): boolean {
  return path.startsWith("/api/") && Boolean(getCurrentAccessToken());
}

// Authenticated `/api/**` asset URLs are fetched with Bearer JWT auth and
// bound via object URLs because browser `<img>` elements cannot set headers.
export function useAssetSource(path: string) {
  const [asset, setAsset] = useState<{ path: string; url: string }>();
  const needsAuth = requiresAuthenticatedFetch(path);

  useEffect(() => {
    if (!needsAuth || !path) return;
    const abort = new AbortController();
    let url: string | undefined;
    void authFetch(path, { signal: abort.signal })
      .then(async (response) => {
        if (!response.ok) throw new Error();
        const blob = await response.blob();
        if (abort.signal.aborted) return;
        url = URL.createObjectURL(blob);
        setAsset({ path, url });
      })
      .catch(() => {
        if (!abort.signal.aborted) setAsset({ path, url: "data:," });
      });
    return () => {
      abort.abort();
      if (url) URL.revokeObjectURL(url);
    };
  }, [needsAuth, path]);

  return needsAuth ? (asset?.path === path ? asset.url : "") : path;
}
