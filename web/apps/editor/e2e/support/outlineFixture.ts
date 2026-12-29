import { expect, type APIRequestContext } from "@playwright/test";
import type {
  DocumentCommand,
  SnapshotEnvelope,
} from "@open-office/schema/artifact";
import { createDocumentFixture, deleteFixture } from "./fixtures.js";
import { api } from "./formattedDocument.js";

export async function outlineFixture(request: APIRequestContext) {
  const file = await createDocumentFixture(request, "滨水空间调研");
  const url = api + file.artifactId;
  const read = async () => {
    const { artifact } = (await (
      await request.get(url + "/snapshot")
    ).json()) as SnapshotEnvelope;
    if (artifact.payload.kind !== "document") throw Error("需要正文");
    return { revision: artifact.revision, model: artifact.payload.data };
  };
  const remove = () => deleteFixture(request, file);
  try {
    const { model, revision } = await read();
    const first = model.blocks[0];
    const commands: DocumentCommand[] = [
      {
        type: "replaceBlockText",
        blockId: first.id,
        content: { text: "第一章 走访安排", runs: [] },
      },
      ...[
        "1.1 沿河步道",
        "1.1.1 桥下广场",
        "安排两位记录员分别统计早晚人流。",
        "第二章 观察结果",
        "（一）工作日",
        "## 待复核",
        "第三章 已手动排除",
      ].map((text, i): DocumentCommand => ({
        type: "insertBlock",
        index: i + 1,
        block: {
          ...first,
          id: "walk-" + i,
          content: { text, runs: [] },
          presentation: {
            ...first.presentation,
            spacingAfter: 9,
            ...(i === 6 ? { outlineLevel: 0 } : {}),
          },
        },
      })),
    ];
    const transactionId = crypto.randomUUID();
    const response = await request.post(url + "/transactions", {
      headers: {
        "If-Match": '"' + revision + '"',
        "x-transaction-id": transactionId,
      },
      data: {
        artifactId: file.artifactId,
        transactionId,
        intentId: transactionId,
        baseRevision: revision,
        protocolVersion: 1,
        actorId: "outline-fixture",
        origin: "local",
        commands: commands.map((payload) => ({
          commandId: crypto.randomUUID(),
          typeId: "document." + payload.type,
          payload,
        })),
      },
    });
    expect(response.ok(), await response.text()).toBeTruthy();
    return { file, read, remove, url };
  } catch (error) {
    await remove();
    throw error;
  }
}
