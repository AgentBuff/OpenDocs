import { expect, it } from "vitest";
import {
  acknowledgeDirectory,
  directoryExpired,
  directoryGeneration,
  inspectDirectoryResponse,
  subscribeDirectory,
} from "../src/runtime/directoryAccess.js";

it("requires an access check started after the last expiry, without consuming the response", async () => {
  const events: boolean[] = [];
  const stop = subscribeDirectory(() => events.push(directoryExpired()));
  const expire = () =>
    Response.json({ code: "directory_expired" }, { status: 503 });
  const stale = directoryGeneration();
  const response = await inspectDirectoryResponse(expire());
  expect(await response.json()).toEqual({ code: "directory_expired" });
  const first = directoryGeneration();
  acknowledgeDirectory(stale);
  expect(directoryExpired()).toBe(true);
  await inspectDirectoryResponse(expire());
  acknowledgeDirectory(first);
  expect(directoryExpired()).toBe(true);
  await inspectDirectoryResponse(Response.json({ ok: true }));
  expect(directoryExpired()).toBe(true);
  acknowledgeDirectory(directoryGeneration());
  stop();
  expect(events).toEqual([true, true, false]);
});

it("leaves the viewer mounted for unrelated outages or badly formed responses", async () => {
  for (const response of [
    Response.json({ code: "database_busy" }, { status: 503 }),
    Response.json({ code: "directory_expired" }, { status: 400 }),
    new Response("upstream unavailable", {
      status: 503,
      headers: { "content-type": "application/json" },
    }),
  ]) {
    expect(await inspectDirectoryResponse(response)).toBe(response);
    expect(directoryExpired()).toBe(false);
  }
});
