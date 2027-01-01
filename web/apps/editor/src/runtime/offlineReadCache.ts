import { accountStorage } from "../auth/accountStorage.js";
import { isDirectoryExpiry } from "./directoryAccess.js";

/** Cache only validated read DTOs. Transactions and authoritative snapshots never use this fallback. */
const PREFIX = "open-office:offline-read:v1:";
export function cacheRead(key: string, value: unknown, storage = accountStorage()): void {
  try { storage.setItem(PREFIX + key, JSON.stringify(value)); } catch { /* Online reads still work if the browser storage is full. */ }
}
export function forgetCachedRead(key: string, storage = accountStorage()): void {
  try { storage.removeItem(PREFIX + key); } catch { /* Storage can be unavailable. */ }
}
export async function cachedRead<T>(key: string, read: (storage: Storage) => Promise<T>, parse: (value: unknown) => T): Promise<T> {
  const storage = accountStorage();
  try {
    const value = await read(storage);
    if (storage !== accountStorage()) throw new Error("登录账号已更改，请重新打开文件。");
    cacheRead(key, value, storage);
    return value;
  }
  catch (reason) {
    const status = reason && typeof reason === "object" && "status" in reason ? Number(reason.status) : null;
    if (isDirectoryExpiry(reason) || status === 401 || status === 403 || status === 404) { forgetCachedRead(key, storage); throw reason; }
    const disconnected = typeof navigator !== "undefined" && !navigator.onLine;
    const transient = status !== null ? status >= 500 : disconnected || reason instanceof TypeError;
    if (!transient || storage !== accountStorage()) throw reason;
    let raw: string | null = null;
    try { raw = storage.getItem(PREFIX + key) ?? null; } catch { /* Keep the original network error. */ }
    if (raw !== null) {
      try { return parse(JSON.parse(raw)); } catch { forgetCachedRead(key, storage); }
    }
    throw reason;
  }
}
