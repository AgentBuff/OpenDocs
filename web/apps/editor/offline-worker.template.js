/* Only immutable shell resources and viewed assets are cached here. Domain queues live in canonical sessions. */
const CACHE = "__OO_CACHE_NAME__";
const PRECACHE = __OO_SHELL_ASSETS__;
const cacheKey = raw => {
  const url = new URL(raw, self.location.origin);
  url.searchParams.delete("t");
  return url.href;
};
const assetAllowed = url => url.origin === self.location.origin
  && (!url.pathname.startsWith("/api/") || /^\/api\/artifacts\/[^/]+\/assets\/[^/]+$/.test(url.pathname))
  && !url.pathname.endsWith("/oo-offline-worker.js");
const immutableBuildResource = url => url.pathname.startsWith("/assets/") && /\.(?:js|css|wasm)$/.test(url.pathname);
const cacheGenerations = new Map();
const cacheChanges = new Map();
const cacheGeneration = key => cacheGenerations.get(key) ?? 0;
function changeCache(key, operation) {
  const work = (cacheChanges.get(key) ?? Promise.resolve()).then(operation);
  cacheChanges.set(key, work);
  return work.finally(() => { if (cacheChanges.get(key) === work) cacheChanges.delete(key); });
}
async function keep(cache, key, response, generation = cacheGeneration(key)) {
  if (!response.ok || response.type === "opaque") return false;
  return changeCache(key, async () => {
    if (generation !== cacheGeneration(key)) return false;
    try { await cache.put(key, response.clone()); return generation === cacheGeneration(key); }
    catch { return false; } // Quota failures must never turn a successful online read into a failure.
  });
}
self.addEventListener("install", event => {
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE);
    await Promise.all(PRECACHE.map(async path => {
      const response = await fetch(path, {cache:"no-store"});
      if (!response.ok) throw new Error("离线资源未就绪");
      if (!await keep(cache, cacheKey(path), response)) throw new Error("无法保存离线资源");
    }));
    await self.skipWaiting();
  })());
});
self.addEventListener("activate", event => {
  event.waitUntil((async () => {
    // Existing windows can still execute older hashed bundles after clients.claim(). Their
    // deferred modules must remain available offline, so activation never evicts their caches.
    await self.clients.claim();
  })());
});
const warming = new Map();
async function fetchWarm(url) {
  const controller = new AbortController();
  let timer;
  try {
    return await Promise.race([
      (async () => {
        const response = await fetch(url, {cache:"no-store", signal:controller.signal});
        // Fetch resolves at headers. Keep the deadline active until the body is
        // complete, otherwise a stalled font/WASM body can occupy warming forever.
        if (response.ok) await response.clone().arrayBuffer();
        return response;
      })(),
      new Promise((_, reject) => { timer = setTimeout(() => { controller.abort(); reject(new Error("离线资源预热超时")); }, 25_000); }),
    ]);
  } finally { clearTimeout(timer); }
}
function warmResource(cache, raw) {
  let url;
  try { url = new URL(raw, self.location.origin); } catch { return Promise.resolve(false); }
  if (!assetAllowed(url)) return Promise.resolve(true);
  const key = cacheKey(url);
  if (warming.has(key)) return warming.get(key);
  const generation = cacheGeneration(key);
  const work = (async () => {
    try {
      // Normal page reads remain network-first. Warming only fills missing shell
      // entries, so a completed font/module cannot trigger another full download.
      // Protected asset warm-ups still revalidate access even when already cached.
      if (!url.pathname.startsWith("/api/") && await cache.match(key)) return true;
      const response = await fetchWarm(url);
      if (generation !== cacheGeneration(key)) return false;
      if (response.status === 404 && immutableBuildResource(url) && await cachedVersion(key)) return true;
      if (response.status === 401 || response.status === 403 || response.status === 404) {
        await forgetEveryVersion(key); return false;
      }
      const saved = await keep(cache, key, response, generation);
      return generation === cacheGeneration(key) && (saved || Boolean(await cache.match(key)));
    } catch { return generation === cacheGeneration(key) && Boolean(await cache.match(key).catch(() => null)); }
  })().finally(() => { if (warming.get(key) === work) warming.delete(key); });
  warming.set(key, work);
  return work;
}
self.addEventListener("message", event => {
  if (event.data?.type !== "warm" || !Array.isArray(event.data.urls)) return;
  event.waitUntil((async () => {
    const cache = await caches.open(CACHE).catch(() => null);
    if (!cache) { event.ports[0]?.postMessage({ready:false}); return; }
    let complete = event.data.urls.length <= 1200;
    // Warm only resources the app already requested, plus its navigation shell.
    for (const raw of event.data.urls.slice(0, 1200)) {
      if (!await warmResource(cache, raw)) complete = false;
    }
    event.ports[0]?.postMessage({ready:complete});
  })());
});
async function cachedVersion(key) {
  await cacheChanges.get(key);
  const current = await caches.open(CACHE).catch(() => null);
  const found = await current?.match(key).catch(() => null);
  if (found) return found;
  for (const name of (await caches.keys().catch(() => [])).reverse()) {
    if (name === CACHE || !name.startsWith("open-office-shell-")) continue;
    const cache = await caches.open(name).catch(() => null);
    const saved = await cache?.match(key).catch(() => null);
    if (saved) return saved;
  }
}
async function forgetEveryVersion(key) {
  cacheGenerations.set(key, cacheGeneration(key) + 1);
  await changeCache(key, async () => {
    for (const name of await caches.keys().catch(() => [])) if (name.startsWith("open-office-shell-")) {
      const cache = await caches.open(name).catch(() => null);
      await cache?.delete(key).catch(() => false);
    }
  });
}
self.addEventListener("fetch", event => {
  const request = event.request;
  if (request.method !== "GET") return;
  const url = new URL(request.url);
  if (!assetAllowed(url)) return;
  // Downloads must check the active viewer and must never replace the cached app shell.
  if (url.pathname.startsWith("/api/") && (request.cache === "no-store" || request.mode === "navigate")) return;
  const navigation = request.mode === "navigate";
  const key = navigation ? cacheKey("/") : cacheKey(url);
  const generation = cacheGeneration(key);
  event.respondWith((async () => {
    const cache = await caches.open(CACHE).catch(() => null);
    try {
      const response = await fetch(request);
      if (response.status === 404 && immutableBuildResource(url)) {
        // A deployment may remove old immutable build URLs while a live old window needs one.
        const saved = await cachedVersion(key);
        if (saved) return saved;
      }
      if (response.status === 401 || response.status === 403 || response.status === 404) {
        await forgetEveryVersion(key);
        return response;
      }
      if (response.status >= 500) {
        const saved = await cachedVersion(key);
        if (saved) return saved;
      }
      if (cache) await keep(cache, key, response, generation);
      return response;
    } catch (error) {
      const saved = await cachedVersion(key);
      if (saved) return saved;
      throw error;
    }
  })());
});
