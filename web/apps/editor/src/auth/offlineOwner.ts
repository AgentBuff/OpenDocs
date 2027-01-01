import { getCurrentAccessToken, loadActorSnapshot } from "./storage.js";
import { isTokenExpired } from "./jwt.js";
import { getOfficeBasePath, prefixOfficeApiUrl } from "../runtime/officeBase.js";

// Local draft eligibility only. A previous login on this browser must not
// reopen another session's documents. Never store a bearer in the file marker.
export function offlineOwnerKey(id: string) { return "oo.offlineOwner." + id; }

export function offlineMarker(id: string) {
  try { return localStorage.getItem(offlineOwnerKey(id)); } catch { return null; }
}

export function revokeOfflineOwner(id: string) {
  try { localStorage.removeItem(offlineOwnerKey(id)); } catch { /* Offline access also requires readable storage. */ }
}

export async function ownerStamp(id: string) {
  const token = getCurrentAccessToken();
  const actor = loadActorSnapshot();
  if (!token || isTokenExpired(token) || !actor || !crypto.subtle) return null;
  const bytes = new TextEncoder().encode(JSON.stringify([getOfficeBasePath(), id, actor.userId, actor.tenantId, token]));
  const digest = await crypto.subtle.digest("SHA-256", bytes);
  return getCurrentAccessToken() === token ? btoa(String.fromCharCode(...new Uint8Array(digest))) : null;
}

export async function canResumeDraft() {
  const query = new URLSearchParams(location.search);
  const id = query.get("doc");
  const base = getOfficeBasePath();
  const isHomePath = location.pathname === "/" || (base !== "" && (location.pathname === base || location.pathname === `${base}/`));
  if (!id || !isHomePath || query.has("fill") || query.has("shared") || query.has("presentationMode")) return false;
  try {
    const stamp = await ownerStamp(id);
    if (!stamp || offlineMarker(id) !== stamp) return false;
    return await fetch(prefixOfficeApiUrl("/api/health"), { cache: "no-store", signal: AbortSignal.timeout(3000) })
      .then(() => false, error => error instanceof TypeError && offlineMarker(id) === stamp);
  } catch { return false; }
}

