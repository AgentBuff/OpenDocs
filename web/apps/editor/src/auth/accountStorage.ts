import { getOfficeBasePath } from "../runtime/officeBase.js";
import { decodeJwtPayload, tokenDeadline } from "./jwt.js";
import { getCurrentAccessToken, type AuthenticatedActor } from "./storage.js";

// Scope local recovery to the server-confirmed principal. A token renewal must
// not strand that user's queue, nor can a new owner inherit the old queue.
// This separates application reads, not access to the browser's storage itself.
type Principal = Pick<AuthenticatedActor, "tenantId" | "userId">;
let active: { token: string; deadline: number; storage: Storage } | undefined;
const isolated = scopedStorage("isolated-" + (globalThis.crypto?.randomUUID?.() ?? Math.random()));

export function bindAccountStorage(actor: Principal, token: string) {
  const issuer = decodeJwtPayload(token)?.iss;
  const scope = JSON.stringify([getOfficeBasePath(), issuer, actor.tenantId, actor.userId]);
  active = { token, deadline: tokenDeadline(token), storage: scopedStorage(scope) };
}

export function accountStorage(): Storage {
  // The Studio bridge already replaces browser storage with per-frame memory.
  // Before verification there is no durable namespace to reclaim.
  return active && active.token === getCurrentAccessToken() ? active.storage : isolated;
}

export function accountChanged(token: string | null) {
  return !!active && token !== active.token;
}

// A sleeping tab may dispatch its online listener before its timer runs.
export function accountExpired(token: string | null) {
  return !!active && active.token === token && Date.now() >= active.deadline;
}

function scopedStorage(scope: string): Storage {
  const marker = "account:" + encodeURIComponent(scope) + ":";
  const prefix = /^(open-office:[^:]+:|oo:doc-protection:)/;
  const physical = (key: string) => {
    const head = prefix.exec(key)?.[0];
    if (!head) throw new Error("无效的本地草稿键");
    return head + marker + key.slice(head.length);
  };
  // Leave the key family visible for quota handling. Never enumerate another
  // account's draft leases, including unowned keys left by older versions.
  const storage: Storage = {
    get length() { return localStorage.length; },
    key(index: number) {
      const key = localStorage.key(index);
      const head = key && prefix.exec(key)?.[0];
      if (!key || !head || !key.startsWith(head + marker)) return null;
      return head + key.slice(head.length + marker.length);
    },
    getItem(key: string) { return localStorage.getItem(physical(key)); },
    setItem(key: string, value: string) { localStorage.setItem(physical(key), value); },
    removeItem(key: string) { localStorage.removeItem(physical(key)); },
    clear() {
      for (let i = storage.length - 1; i >= 0; i--) {
        const key = storage.key(i);
        if (key !== null) storage.removeItem(key);
      }
    },
  };
  return storage;
}
