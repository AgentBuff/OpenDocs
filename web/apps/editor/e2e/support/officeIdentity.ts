import type { Page } from "@playwright/test";
import { sessionForToken, sheetHeaders, sheetIssuer } from "./sheetIdentity.js";

// Only scripts/test-candidate.mjs runs frozen pre-Core releases.
const legacy = process.env.OO_LEGACY_CANDIDATE === "1" && !process.env.SHEET_TEST_KEY;
export const hasTestIdentities = legacy || Boolean(process.env.SHEET_TEST_KEY);
export function actorHeaders(user: string): Record<string, string> {
  if (legacy) return { "x-oo-user": user };
  return sheetHeaders(user);
}

// API calls use a bearer. A browser signs in through the app's token store,
// so fetches, callbacks and event streams all use the selected account.
export function actorSession(headers: Record<string, string>) {
  if (legacy) return { extraHTTPHeaders: headers };
  const bearer = headers.Authorization;
  if (!bearer?.startsWith("Bearer ")) throw new Error("缺少 Core 测试身份");
  return sessionForToken(bearer.slice(7), "http://127.0.0.1:" + process.env.OO_E2E_WEB_PORT);
}

export async function signInAs(page: Page, headers: Record<string, string>) {
  if (legacy) return page.setExtraHTTPHeaders(headers);
  const session = actorSession(headers);
  if (!("storageState" in session)) throw new Error("缺少浏览器测试会话");
  await page.context().setExtraHTTPHeaders({});
  const state = session.storageState.origins[0];
  // On an existing Office tab, switch only the token before the next navigation.
  // Resetting all origin state would discard drafts and race the offline worker.
  if (new URL(page.url()).origin === state.origin) {
    await page.evaluate(({ name, value }) => localStorage.setItem(name, value), state.localStorage[0]);
  } else {
    await page.context().setStorageState(session.storageState);
  }
}

// Enrol a generated identity before granting it access. No changes to
// Office ACLs, and unknown users remain outside the issuer's directory.
export async function fixtureMember(user: string) {
  if (legacy) return user;
  const response = await fetch(sheetIssuer + "/fixtures/member", {
    method: "POST", headers: sheetHeaders(user), redirect: "error", signal: AbortSignal.timeout(5000),
  });
  if (response.status !== 204) throw new Error("测试成员登记失败 " + response.status);
  return user;
}
