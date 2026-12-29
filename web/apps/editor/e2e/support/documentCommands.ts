import { expect, type APIRequestContext } from "@playwright/test";
import type { DocumentCommand, SnapshotEnvelope } from "@open-office/schema/artifact";

export function snapshot(request: APIRequestContext, id: string) {
  const endpoint = "http://127.0.0.1:8788/api/artifacts/" + id;
  const read = async () => {
    const { artifact } = (await (await request.get(endpoint + "/snapshot")).json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("预期为文档");
    return { revision: artifact.revision, model: artifact.payload.data };
  };
  return { read, endpoint };
}

export async function seed(request: APIRequestContext, id: string, commands: DocumentCommand[]) {
  const { read, endpoint } = snapshot(request, id);
  const start = await read();
  const transactionId = crypto.randomUUID();
  const res = await request.post(endpoint + "/transactions", {
    headers: {
      "if-match": '"' + start.revision + '"',
      "x-transaction-id": transactionId,
    },
    data: {
      protocolVersion: 1,
      artifactId: id,
      baseRevision: start.revision,
      transactionId,
      intentId: crypto.randomUUID(),
      actorId: "format-fixture",
      origin: "local",
      commands: commands.map((payload) => ({
        typeId: "document." + payload.type,
        commandId: crypto.randomUUID(),
        payload,
      })),
    },
  });
  expect(res.ok(), await res.text()).toBe(true);
}
