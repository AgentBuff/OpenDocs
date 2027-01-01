import { getOfficeBasePath } from "../runtime/officeBase.js";

/** Only cache readiness lives here; canonical sessions own document persistence and HTTP writes. */
let registration: Promise<ServiceWorkerRegistration> | null = null;
let pendingEngines = 0;
let engineReady = false;
let engineFailed = false;
let resourceGeneration = 0;
let scheduleWarm: (() => void) | null = null;

/** Called at the app's canonical engine loading boundaries, including an already cached binding. */
export function trackOfflineEngineLoad<T>(promise: Promise<T>): Promise<T> {
  pendingEngines += 1; engineFailed = false; resourceGeneration += 1;
  if (typeof document !== "undefined") document.documentElement.dataset.offlineShell = "preparing";
  scheduleWarm?.();
  return promise.then(value => { engineReady = true; return value; }, error => { engineFailed = true; throw error; }).finally(() => {
    pendingEngines -= 1; resourceGeneration += 1; scheduleWarm?.();
  });
}
function cacheableResource(raw: string): boolean {
  const url = new URL(raw, location.origin);
  if (getOfficeBasePath()) {
    return url.origin === location.origin && !url.search && /^\/(office\/)?(assets|fonts)\//.test(url.pathname);
  }
  if (url.origin !== location.origin) return false;
  if (import.meta.env.MODE === "development") return /^\/(?:@|node_modules\/|src\/|assets\/|fonts\/|packages\/)/.test(url.pathname);
  return !url.search && (/^\/assets\/.+\.(?:js|css|wasm)$/.test(url.pathname) || /^\/fonts\/[\w./-]+\.woff2?$/.test(url.pathname));
}
// A document initially opened at /office is outside /office/ until its next
// navigation. Wait for this specific registration, even after replaceState.
async function waitForActivation(reg: ServiceWorkerRegistration) {
  if (reg.active?.state === "activated") return;
  const worker = reg.installing ?? reg.waiting ?? reg.active;
  if (!worker) throw new Error("Office 离线服务尚未安装");
  await new Promise<void>((resolve, reject) => {
    const check = () => {
      if (worker.state !== "activated" && worker.state !== "redundant") return;
      worker.removeEventListener("statechange", check);
      if (worker.state === "activated") resolve();
      else reject(new Error("Office 离线服务未能激活"));
    };
    worker.addEventListener("statechange", check);
    check();
  });
}
export async function registerOfflineShell(): Promise<void> {
  if (!("serviceWorker" in navigator) || !window.isSecureContext || registration) return;
  const base = getOfficeBasePath();
  const scope = base + "/";
  // The gateway only caches a production build with a concrete asset manifest.
  if (base && import.meta.env.MODE === "development") {
    document.documentElement.dataset.offlineShell = "unavailable";
    return;
  }
  if (base && location.pathname === base) history.replaceState(history.state, "", scope + location.search + location.hash);
  document.documentElement.dataset.offlineShell = "preparing";
  try {
    registration = navigator.serviceWorker.register(scope + "oo-offline-worker.js", { scope, updateViaCache: "none" });
    const ready = await registration;
    await waitForActivation(ready);
    let scheduled: ReturnType<typeof setTimeout> | undefined;
    let inFlight = false;
    let dirty = false;
    let validationGeneration = 0;
    const observedResources = new Set<string>([new URL(scope, location.origin).href]);
    const confirmedResources = new Set<string>();
    const rememberResources = (entries: readonly PerformanceEntry[]) => {
      let changed = false;
      for (const entry of entries) if (cacheableResource(entry.name) && !observedResources.has(entry.name)) {
        observedResources.add(entry.name); changed = true;
      }
      return changed;
    };
    const currentImages = () => Array.from(document.images).filter(image => (image.currentSrc || image.getAttribute("src")) && cacheableResource(image.currentSrc || image.src));
    const warm = () => {
      scheduled = undefined;
      if (inFlight) { dirty = true; return; }
      const worker = ready.active;
      if (!worker) return;
      if (rememberResources(performance.getEntriesByType("resource"))) resourceGeneration += 1;
      // Only send unconfirmed resources, in bounded batches. Font Unicode subsets can
      // finish hundreds of requests while an earlier warm batch is still being cached.
      const urls = [...observedResources].filter(url => !confirmedResources.has(url)).slice(0, 1200);
      const generation = resourceGeneration;
      const validation = validationGeneration;
      inFlight = true; dirty = false;
      const channel = new MessageChannel();
      let settled = false;
      const finish = (complete: boolean) => {
        if (settled) return;
        settled = true; clearTimeout(timeout); channel.port1.close(); inFlight = false;
        if (complete && validation === validationGeneration) urls.forEach(url => confirmedResources.add(url));
        if (dirty || generation !== resourceGeneration || validation !== validationGeneration
          || complete && [...observedResources].some(url => !confirmedResources.has(url))) { scheduleWarm?.(); return; }
        const images = currentImages();
        const pendingImages = images.some(image => !image.complete);
        const failedImages = images.some(image => image.complete && image.naturalWidth === 0);
        document.documentElement.dataset.offlineShell = complete && engineReady && !engineFailed && pendingEngines === 0 && !pendingImages && !failedImages
          ? "ready" : engineFailed || failedImages || !complete ? "unavailable" : "preparing";
      };
      const timeout = setTimeout(() => finish(false), 30_000);
      channel.port1.onmessage = event => finish(event.data?.ready === true);
      worker.postMessage({ type: "warm", urls }, [channel.port2]);
    };
    scheduleWarm = () => {
      dirty = true;
      document.documentElement.dataset.offlineShell = "preparing";
      if (!inFlight && scheduled === undefined) scheduled = setTimeout(warm, 0);
    };
    // Resource entries appear only on completion. Observing them closes the initial in-flight
    // gap; explicit engine tracking prevents an early batch from claiming WASM is ready.
    if (typeof PerformanceObserver !== "undefined") {
      const observer = new PerformanceObserver(list => {
        // Repeated timings for warm-up fetches or an already viewed URL add no new
        // resource. They must not recursively start another full warm-up.
        if (!rememberResources(list.getEntries())) return;
        resourceGeneration += 1; scheduleWarm?.();
      });
      observer.observe({ type: "resource", buffered: true });
    }
    let imageStates = new Map<HTMLImageElement, string>();
    const imageChanged = () => {
      const next = new Map(currentImages().map(image => [image, `${image.currentSrc || image.src}\0${image.complete}\0${image.naturalWidth}`]));
      if (next.size === imageStates.size && [...next].every(([image, state]) => imageStates.get(image) === state)) return;
      imageStates = next; resourceGeneration += 1; scheduleWarm?.();
    };
    const imageLoaded = (event: Event) => { if (event.target instanceof HTMLImageElement) imageChanged(); };
    document.addEventListener("load", imageLoaded, true);
    document.addEventListener("error", imageLoaded, true);
    const imageObserver = new MutationObserver(records => {
      if (records.some(record => record.type === "attributes" && record.target instanceof HTMLImageElement
        || [...record.addedNodes, ...record.removedNodes].some(node => node instanceof Element && (node.matches("img") || node.querySelector("img"))))) imageChanged();
    });
    imageObserver.observe(document.documentElement, { childList: true, subtree: true, attributes: true, attributeFilter: ["src", "srcset"] });
    imageChanged();
    scheduleWarm();
    window.addEventListener("online", () => {
      validationGeneration += 1;
      resourceGeneration += 1; scheduleWarm?.();
    });
    navigator.serviceWorker.addEventListener("controllerchange", () => {
      validationGeneration += 1; confirmedResources.clear(); scheduleWarm?.();
    });
  } catch { document.documentElement.dataset.offlineShell = "unavailable"; registration = null; }
}
