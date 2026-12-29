import { expect, type Page } from "@playwright/test";
export const pdfRoot = "http://127.0.0.1:8788/api/artifacts";
export const pdfButton = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
export function pdfFixture(extra: string[] = [], titles = ["Procurement", "Delivery", "Settlement"], rotations: readonly number[] = []) {
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${titles.map((_, i) => `${4 + 2 * i} 0 R`).join(" ")}] /Count ${titles.length} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
  ];
  for (const [i, title] of titles.entries()) {
    const content =
      "0.12 0.43 0.85 rg 0 0 100 80 re f\n0 0 0 rg BT /F1 26 Tf 62 440 Td (" +
      title +
      ") Tj 0 -56 Td /F1 15 Tf (AgentBuff Office) Tj ET\n" + (extra[i] ?? "");
    objects.push(
      "<< /Type /Page /Parent 2 0 R " + (rotations[i] ? `/Rotate ${rotations[i]} ` : "") + "/MediaBox [0 0 " +
        (i === 1 ? "600 500" : "420 560") +
        "] /Resources << /Font << /F1 3 0 R >> >> /Contents " +
        (5 + i * 2) +
        " 0 R >>",
      "<< /Length " + content.length + " >>\nstream\n" + content + "endstream",
    );
  }
  let pdf = "%PDF-1.4\n";
  let table = "xref\n0 " + (objects.length + 1) + "\n0000000000 65535 f \n";
  for (const [i, obj] of objects.entries()) {
    table += String(pdf.length).padStart(10, "0") + " 00000 n \n";
    pdf += i + 1 + " 0 obj\n" + obj + "\nendobj\n";
  }
  return Buffer.from(
    pdf +
      table +
      "trailer\n<< /Size " +
      (objects.length + 1) +
      " /Root 1 0 R >>\nstartxref\n" +
      pdf.length +
      "\n%%EOF\n",
  );
}
export async function uploadPdf(page: Page, buffer = pdfFixture()) {
  await page.goto("/");
  const file = page.waitForEvent("filechooser");
  await page.locator(".head-actions").getByText("导入文件").click();
  const created = page.waitForResponse(
    (r) => r.url().includes("/api/artifacts/import") && r.request().method() === "POST",
  );
  await (await file).setFiles({ name: "审批记录.pdf", mimeType: "application/pdf", buffer });
  const resp = await created;
  expect(resp.ok(), await resp.text()).toBeTruthy();
  return (await resp.json()).id as string;
}
export async function selectPdfText(page: Page, title: string) {
  const text = page.locator(".pdf-text").getByText(title, { exact: true });
  await text.first().dblclick();
  await expect(pdfButton(page, "高亮")).toBeEnabled();
}
