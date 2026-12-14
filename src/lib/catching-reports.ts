import type { BatchRecord } from "@/app/batch-store";
import { listSheetBatches, listSheetCatchingBreakdown, type CatchingBreakdownRow } from "@/lib/google-sheets";

function batchKey(value: string | number | null | undefined) {
  return String(value ?? "").trim().toLocaleUpperCase("en-US").replace(/\s+/g, "");
}

// Every batch with its catching breakdown rows, newest input date first.
export async function buildCatchingReports(): Promise<{ batch: BatchRecord; breakdownRows: CatchingBreakdownRow[] }[]> {
  const [batches, breakdownRows] = await Promise.all([listSheetBatches(), listSheetCatchingBreakdown()]);
  const reportByBatch = new Map(batches.map((batch) => [batchKey(batch.batchNumber), { batch, breakdownRows: [] as CatchingBreakdownRow[] }]));
  const breakdownByBatch = new Map<string, CatchingBreakdownRow[]>();

  for (const row of breakdownRows) {
    const key = batchKey(row.batchNumber);
    if (!key) continue;
    const rows = breakdownByBatch.get(key) ?? [];
    rows.push(row);
    breakdownByBatch.set(key, rows);
  }
  for (const [key, rows] of breakdownByBatch) {
    const report = reportByBatch.get(key);
    if (report) report.breakdownRows = rows.sort((a, b) => a.date.localeCompare(b.date));
  }

  return [...reportByBatch.values()].sort((a, b) =>
    b.batch.inputDate.localeCompare(a.batch.inputDate)
    || String(a.batch.batchNumber ?? "").localeCompare(String(b.batch.batchNumber ?? ""), "en-US", { numeric: true }),
  );
}
