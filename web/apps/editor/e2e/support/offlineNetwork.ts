import type { BrowserContext } from "@playwright/test";

/** Keep API traffic offline through Chromium's transient online event during
 * beforeunload/navigation. CDP offline mode still tests the real cached shell. */
export async function controlOfflineNetwork(context: BrowserContext) {
  let offline = false;
  const blocked: Array<{ method: string; url: string }> = [];
  await context.route("**/api/**", async route => {
    if (offline) {
      blocked.push({ method: route.request().method(), url: route.request().url() });
      await route.abort("internetdisconnected");
    } else await route.continue();
  });
  return {
    blocked,
    async setOffline(value: boolean) {
      offline = value;
      await context.setOffline(value);
    },
  };
}
