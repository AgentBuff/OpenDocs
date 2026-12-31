import { getCurrentAccessToken, loadActorSnapshot } from "./storage.js";
import { isTokenExpired } from "./jwt.js";

// Local draft eligibility only. A previous login on this browser must not
// reopen another session's documents. Never store a bearer in the file marker.
export async function ownerStamp(id: string) {
  const token = getCurrentAccessToken();
  const actor = loadActorSnapshot();
  if (!token || isTokenExpired(token) || !actor || !crypto.subtle) return null;
  const bytes = new TextEncoder().encode(JSON.stringify([id, actor.userId, actor.tenantId, token]));
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return getCurrentAccessToken() === token ? btoa(String.fromCharCode(...new Uint8Array(digest))) : null;
}

export async function canResumeDraft() {
  const query = new URLSearchParams(location.search);
  const id = query.get("doc");
  if (!id || location.pathname !== "/" || query.has("fill") || query.has("shared") || query.has("presentationMode")) return false;
  try {
    const stamp = await ownerStamp(id);
    if (!stamp || localStorage.getItem("oo.offlineOwner." + id) !== stamp) return false;
    return await fetch("/api/health", { cache: "no-store", signal: AbortSignal.timeout(3000) })
      .then(() => false, error => error instanceof TypeError);
  } catch { return false; }
}

