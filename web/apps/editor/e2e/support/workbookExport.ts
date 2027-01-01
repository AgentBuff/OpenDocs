import { expect, type APIRequestContext } from "@playwright/test";
import type { SheetModel } from "@open-office/schema/artifact";
import { apiRoot, deleteFixture } from "./fixtures.js";

const root = apiRoot + "/artifacts";

export async function readXlsxSheets(request: APIRequestContext, buffer: Buffer, name = "导出复核.xlsx"): Promise<SheetModel[]> {
  const response = await request.post(root + "/import", {
    multipart: { mode: "strict", file: {
      name, mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", buffer,
    } },
  });
  expect(response.ok(), await response.text()).toBeTruthy();
  const { id } = await response.json();
  try {
    const snapshot = await request.get(root + "/" + id + "/snapshot");
    expect(snapshot.ok()).toBeTruthy();
    return (await snapshot.json()).artifact.payload.data.sheets;
  } finally {
    await deleteFixture(request, { artifactId: id, revision: 1 });
  }
}
