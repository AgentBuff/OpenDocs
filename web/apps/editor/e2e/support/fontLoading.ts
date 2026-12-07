import type { Page } from "@playwright/test";

/** Hold the real font stylesheet so async selection races remain deterministic. */
export async function delayChineseFont(page: Page) {
  let release = () => {}; let received = () => {};
  const blocked = new Promise<void>(resolve => { release = resolve; });
  const started = new Promise<void>(resolve => { received = resolve; });
  // The offline shell may own the network fetch; context routing covers that worker too.
  await page.context().route("**/fonts/noto-sans-sc/font.css", async route => {
    received(); await blocked; await route.continue();
  });
  return { started, release };
}
