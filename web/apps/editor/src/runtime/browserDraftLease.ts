/** Share an unresolved browser lease through effect replay; release late claims on actual unmount. */
export class BrowserDraftLease<T extends { release(): void }> {
  private lease: T | null = null;
  private pending: Promise<T> | null = null;
  private active = false;
  constructor(private readonly claim: () => Promise<T>) {}
  acquire(): Promise<T> {
    this.active = true;
    if (this.lease) return Promise.resolve(this.lease);
    this.pending ??= Promise.resolve().then(this.claim).then(lease => {
      this.pending = null;
      if (this.active) this.lease = lease;
      else lease.release();
      return lease;
    }, error => { this.pending = null; throw error; });
    return this.pending;
  }
  release(): void {
    this.active = false;
    this.lease?.release();
    this.lease = null;
  }
}

/** Reclaim an abandoned editor's draft only while holding its browser lock. */
export async function claimStoredDraftOwner(storage: Storage, prefix: string, lockPrefix: string, preferred: string, recoverable: (raw: string) => boolean): Promise<{ ownerId: string; release: () => void }> {
  if (typeof navigator === "undefined" || !navigator.locks) return { ownerId: preferred, release: () => undefined };
  const claim = (ownerId: string) => new Promise<{ ownerId: string; release: () => void } | null>((resolve, reject) => {
    void navigator.locks.request(`${lockPrefix}${ownerId}`, { ifAvailable: true }, async lock => {
      if (!lock) { resolve(null); return; }
      let release!: () => void;
      const hold = new Promise<void>(r => { release = r; });
      resolve({ ownerId, release });
      await hold;
    }).catch(reject);
  });
  const own = storage.getItem(`${prefix}${encodeURIComponent(preferred)}`);
  if (own) { const claimed = await claim(preferred); if (claimed) return claimed; }
  for (let index = 0; index < storage.length; index++) {
    const key = storage.key(index);
    if (!key?.startsWith(prefix) || key.slice(prefix.length).includes(":")) continue;
    try { if (!recoverable(storage.getItem(key) ?? "")) continue; } catch { continue; }
    const claimed = await claim(decodeURIComponent(key.slice(prefix.length)));
    if (claimed) return claimed;
  }
  return await claim(preferred) ?? await claim(crypto.randomUUID()) ?? { ownerId: crypto.randomUUID(), release: () => undefined };
}
