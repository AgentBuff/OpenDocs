import { expect, type APIRequestContext, type Page } from "@playwright/test";

// In the two-service review suite the Office page uses the primary API
// through Vite and the Studio fixture sends requests directly to the peer.
const reviewPort = Number(process.env.OO_REVIEW_PEER_PORT ?? 8788);
if (!Number.isInteger(reviewPort) || reviewPort < 1 || reviewPort > 65535) {
  throw new Error("Studio 测试端口无效");
}
export const apiRoot = "http://127.0.0.1:" + reviewPort + "/api";

export interface DocumentFixture {
  artifactId: string;
  revision: number;
}

export async function createDocumentFixture(request: APIRequestContext, title = "E2E document"): Promise<DocumentFixture> {
  const response = await request.post(apiRoot + "/artifacts", {
    data: { kind: "document", title },
  });
  expect(response.ok()).toBeTruthy();
  const artifact = await response.json() as { id: string; version: number };
  return { artifactId: artifact.id, revision: artifact.version };
}

export async function deleteFixture(request: APIRequestContext, fixture: DocumentFixture): Promise<void> {
  const response = await request.delete(`${apiRoot}/artifacts/${fixture.artifactId}`);
  expect(response.ok()).toBeTruthy();
}

export async function readArtifactRevision(request: APIRequestContext, artifactId: string): Promise<number> {
  const response = await request.get(`${apiRoot}/artifacts/${artifactId}`);
  expect(response.ok()).toBeTruthy();
  const artifact = await response.json() as { version: number };
  return artifact.version;
}

export async function readDocumentText(request: APIRequestContext, artifactId: string): Promise<string> {
  const response = await request.get(`${apiRoot}/artifacts/${artifactId}/snapshot`);
  expect(response.ok()).toBeTruthy();
  const payload = await response.json() as {
    artifact: {
      payload: {
        kind: "document";
        data: { blocks?: Array<{ content?: { text?: string } | null }> };
      };
    };
  };
  if (payload.artifact.payload.kind !== "document") throw new Error("E2E fixture 不是 Document");
  return payload.artifact.payload.data.blocks?.map((block) => block.content?.text ?? "").join("\n") ?? "";
}

export async function openDocument(page: Page, artifactId: string): Promise<void> {
  await page.goto(`/?doc=${artifactId}`);
  await expect(page.locator('[contenteditable="true"]').first()).toBeVisible();
}

export async function waitForPersistedText(
  request: APIRequestContext,
  artifactId: string,
  expectedText: string,
): Promise<void> {
  await expect.poll(() => readDocumentText(request, artifactId), { timeout: 12_000 }).toContain(expectedText);
}
