/**
 * Phase 2 Enterprise Upgrade Reference: Bidirectional Inbound/Outbound Sync
 * using Reducto's Office SDK (`@reductoai/xlsx` + `@reductoai/xlsx-editor`).
 *
 * Replaces greenfield workbook generation with lossless in-place mutation of bespoke
 * 15-tab historical LP Portfolio Manager `.xlsx` models, headless cross-sheet formula
 * recalculation (zero Microsoft Office / LibreOffice dependency), and signed webhook
 * refresh of internal BI dashboards the instant an analyst clicks "Approve".
 */

import crypto from "node:crypto";
// Hosted on Reducto's private npm registry (`npm.reducto.ai`):
//   npm install @reductoai/xlsx @reductoai/xlsx-editor
import { ExcelWorkbook } from "@reductoai/xlsx/node";

export interface ExtractedCellWrite {
  sheetName: string;
  cellAddress: string;
  value: number | string;
}

export interface ApprovalWebhookPayload {
  approved_by: string;
  ticker: string;
  metric_ids?: string[];
  cell_overrides?: Record<string, number | string>;
  note?: string;
}

/**
 * 1. Inbound Writeback: Mutate an existing bespoke PM workbook in place while preserving
 *    all untouched sheets, charts, VBA macros, and historical formatting verbatim.
 */
export async function syncBespokePortfolioModel(params: {
  templateWorkbookPath: string;
  outputWorkbookPath: string;
  writes: ExtractedCellWrite[];
}): Promise<void> {
  const book = await ExcelWorkbook.open(params.templateWorkbookPath);

  for (const write of params.writes) {
    const sheet = book.worksheets.getItem(write.sheetName);
    sheet.getRange(write.cellAddress).values = [[write.value]];
  }

  // Reducto's headless formula engine automatically recalculates dependent formulas
  // across all tabs — including `BI_Fact_Feed` (`tbl_Verified_KPIs`) — before lossless save.
  await book.save(params.outputWorkbookPath);
}

/**
 * 2. Outbound Approval Webhook: Fired when an analyst clicks "Approve" inside
 *    the embedded `@reductoai/xlsx-editor` React review canvas.
 */
export async function emitApprovalWebhook(params: {
  shimBaseUrl: string;
  webhookSecret?: string;
  payload: ApprovalWebhookPayload;
}): Promise<Record<string, unknown>> {
  const body = JSON.stringify(params.payload);
  const headers: Record<string, string> = {
    "Content-Type": "application/json",
  };

  if (params.webhookSecret) {
    const digest = crypto
      .createHmac("sha256", params.webhookSecret)
      .update(body, "utf8")
      .digest("hex");
    headers["X-Reducto-Signature"] = `sha256=${digest}`;
  }

  const response = await fetch(
    `${params.shimBaseUrl.replace(/\/$/, "")}/api/v1/webhooks/workbook-approved`,
    {
      method: "POST",
      headers,
      body,
    },
  );

  if (!response.ok) {
    throw new Error(
      `Approval webhook failed (${response.status}): ${await response.text()}`,
    );
  }
  return (await response.json()) as Record<string, unknown>;
}
