import type { BatchRecord } from "@/app/batch-store";

type SheetsResponse = { ok?: boolean; code?: string; error?: string; batches?: BatchRecord[]; batch?: BatchRecord; month?: string };
export type CatchingBreakdownRow = {
  date: string;
  type: string;
  farmerName: string;
  batchNumber: string;
  customerName: string;
  billNo: string;
  disableNob: number;
  disableWeight: number;
  disablePrice: number;
  healthyNob: number;
  healthyWeight: number;
  healthyAverageWeight: number;
  healthyPrice: number;
  healthyAmount: number;
  totalNob: number;
  age?: number | null;
  ageTotalNob?: number | null;
};
export type CatchingVerifyRow = {
  /** Unique per sheet row: date|batch|bill|copy (identical rows get different copy numbers). */
  key: string;
  date: string;
  inputDate: string;
  farmerName: string;
  farm?: string;
  batchNumber: string;
  customerName: string;
  billNo: string;
  totalNob: number;
  totalWeight: number;
  totalPrice: number;
  totalAmount: number;
};
export type KpiSummaryRow = {
  month: string;
  fcr: number | null;
  averageWeight: number | null;
  mortalityRate: number | null;
  pefPassRate: number | null;
};
export type KpiStandardKey = "fcr" | "averageWeight" | "mortalityRate" | "pefPassRate";
// `active` is the card's Active / Inactive status; a missing value means Active.
export type KpiStandardValue = { standard: number | null; active?: boolean };
export type KpiStandards = Record<KpiStandardKey, KpiStandardValue>;
export type KpiBatchPassSummary = { passed: number; failed: number; total: number };
export type KpiBatchPassSummaries = Record<KpiStandardKey, KpiBatchPassSummary>;
type SheetsAction = "list" | "create" | "update" | "breakdownList" | "kpiSummaryList" | "kpiStandardsGet" | "kpiStandardSave" | "kpiStatusSave" | "kpiResultsSave" | "kpiBatchPassSummaryList" | "kpiDashboard" | "catchingVerifyList" | "catchingVerifySave" | "verifiedList";
type SheetsResponseWithBreakdown = SheetsResponse & {
  breakdownRows?: CatchingBreakdownRow[];
  verifyRows?: CatchingVerifyRow[];
  verifiedKeys?: string[];
  saved?: number;
  skipped?: number;
  kpiSummaryRows?: KpiSummaryRow[];
  kpiStandards?: KpiStandards;
  kpiBatchPassSummaries?: KpiBatchPassSummaries;
};

// Google Apps Script is slow (cold starts, whole-sheet reads) and occasionally
// fails with a transient error page. To keep the app fast and reliable:
//  - reads are cached; fresh entries are returned instantly,
//  - slightly stale entries are returned instantly while a background refresh runs,
//  - concurrent callers share one in-flight request,
//  - failed refreshes fall back to the last good data instead of an error,
//  - requests time out and are retried (reads only) on transient failures.
const READ_FRESH_MS = 60_000;
const READ_STALE_MS = 10 * 60_000;
// Healthy Apps Script calls take ~3s; a call that is still running after 15s is
// almost always hung, and a fresh attempt usually succeeds immediately.
const READ_TIMEOUT_MS = 15_000;
const WARM_INTERVAL_MS = 45_000;
const WARM_ACTIVE_MS = 30 * 60_000;
const WRITE_TIMEOUT_MS = 40_000;
const READ_ATTEMPTS = 4;

type CacheEntry = { value?: unknown; hasValue: boolean; fetchedAt: number; version: number; inflight?: Promise<unknown>; load?: () => Promise<unknown>; lastAccess?: number };
const globalForSheets = globalThis as typeof globalThis & { buybackSheetsCache?: { version: number; entries: Map<string, CacheEntry> } };
const cacheState = globalForSheets.buybackSheetsCache ?? (globalForSheets.buybackSheetsCache = { version: 0, entries: new Map() });

function invalidateReadCache() {
  cacheState.version += 1;
  cacheState.entries.clear();
}

function refreshEntry<T>(key: string, load: () => Promise<T>): Promise<T> {
  const version = cacheState.version;
  const entry: CacheEntry = cacheState.entries.get(key) ?? { hasValue: false, fetchedAt: 0, version };
  const inflight = load().then((value) => {
    if (cacheState.version === version) {
      const current = cacheState.entries.get(key) ?? entry;
      current.value = value;
      current.hasValue = true;
      current.fetchedAt = Date.now();
      current.version = version;
      current.inflight = undefined;
      cacheState.entries.set(key, current);
    }
    return value;
  }).catch((error: unknown) => {
    const current = cacheState.entries.get(key);
    if (current?.inflight === inflight) current.inflight = undefined;
    throw error;
  });
  entry.inflight = inflight;
  entry.version = version;
  entry.load = load;
  entry.lastAccess = entry.lastAccess ?? Date.now();
  cacheState.entries.set(key, entry);
  return inflight;
}

// Keep recently used data warm so visitors almost always get a cache hit
// instead of waiting on Apps Script.
function startWarmer() {
  const g = globalThis as typeof globalThis & { buybackSheetsWarmer?: ReturnType<typeof setInterval> };
  if (g.buybackSheetsWarmer) return;
  g.buybackSheetsWarmer = setInterval(() => {
    const now = Date.now();
    for (const [key, entry] of cacheState.entries) {
      if (!entry.load || !entry.hasValue || entry.inflight || entry.version !== cacheState.version) continue;
      if (now - (entry.lastAccess ?? 0) > WARM_ACTIVE_MS || now - entry.fetchedAt < WARM_INTERVAL_MS - 1000) continue;
      refreshEntry(key, entry.load).catch((error) => console.error(`Warm refresh of "${key}" failed`, error));
    }
  }, WARM_INTERVAL_MS);
  g.buybackSheetsWarmer.unref?.();
}

async function cachedRead<T>(key: string, load: () => Promise<T>): Promise<T> {
  startWarmer();
  const entry = cacheState.entries.get(key);
  if (entry) { entry.load = load; entry.lastAccess = Date.now(); }
  if (entry && entry.version === cacheState.version) {
    const age = Date.now() - entry.fetchedAt;
    if (entry.hasValue && age < READ_FRESH_MS) return entry.value as T;
    if (entry.hasValue && age < READ_STALE_MS) {
      if (!entry.inflight) refreshEntry(key, load).catch((error) => console.error(`Background refresh of "${key}" failed`, error));
      return entry.value as T;
    }
    if (entry.inflight) {
      try {
        return await entry.inflight as T;
      } catch (error) {
        if (entry.hasValue) return entry.value as T;
        throw error;
      }
    }
  }
  try {
    return await refreshEntry(key, load);
  } catch (error) {
    const old = cacheState.entries.get(key);
    if (old?.hasValue && old.version === cacheState.version) {
      console.error(`Serving last known "${key}" data because Google Sheets failed`, error);
      return old.value as T;
    }
    throw error;
  }
}

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

class TransientSheetsError extends Error {}

async function requestSheetsOnce(action: SheetsAction, batch: object | undefined, details: object | undefined, timeoutMs: number): Promise<SheetsResponseWithBreakdown> {
  const url = process.env.GOOGLE_APPS_SCRIPT_URL;
  const key = process.env.GOOGLE_SHEETS_API_KEY;
  if (!url || !key) throw new Error("Database is not configured. Set GOOGLE_APPS_SCRIPT_URL and GOOGLE_SHEETS_API_KEY.");

  let response: Response;
  try {
    response = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ key, action, batch, ...details }),
      cache: "no-store",
      redirect: "follow",
      signal: AbortSignal.timeout(timeoutMs),
    });
  } catch (error) {
    const timedOut = error instanceof Error && (error.name === "TimeoutError" || error.name === "AbortError");
    throw new TransientSheetsError(timedOut
      ? "Database did not respond in time. Please try again in a moment."
      : "Database could not be reached. Please try again in a moment.");
  }
  if (!response.ok) {
    if (response.status === 401 || response.status === 403) {
      throw new Error(`Database rejected the request (HTTP ${response.status}). Check that the web app is deployed with access set to Anyone and that GOOGLE_APPS_SCRIPT_URL is the current /exec URL.`);
    }
    if (response.status === 404) {
      throw new Error("Database web app was not found (HTTP 404). Copy the current web app URL from Apps Script deployments.");
    }
    const message = `Database request failed (HTTP ${response.status}).`;
    if (response.status >= 500 || response.status === 429) throw new TransientSheetsError(message);
    throw new Error(message);
  }
  const text = await response.text();
  let result: SheetsResponseWithBreakdown;
  try {
    result = JSON.parse(text) as SheetsResponseWithBreakdown;
  } catch {
    // Apps Script sometimes answers with an HTML error page under load.
    throw new TransientSheetsError("Database returned an unexpected response. Please try again in a moment.");
  }
  if (!result.ok) throw new Error(`Database: ${result.error || "Request failed."}`);
  return result;
}

async function requestSheets(action: SheetsAction, batch?: object, details?: object): Promise<SheetsResponseWithBreakdown> {
  const isRead = action !== "create" && action !== "update" && action !== "kpiStandardSave" && action !== "kpiStatusSave" && action !== "kpiResultsSave" && action !== "catchingVerifySave";
  // Never retry writes: a retried create/update could be applied twice.
  const attempts = isRead ? READ_ATTEMPTS : 1;
  const timeoutMs = isRead ? READ_TIMEOUT_MS : WRITE_TIMEOUT_MS;
  for (let attempt = 1; ; attempt += 1) {
    try {
      return await requestSheetsOnce(action, batch, details, timeoutMs);
    } catch (error) {
      if (!(error instanceof TransientSheetsError) || attempt >= attempts) throw error;
      await sleep(400 * attempt);
    }
  }
}

export async function listSheetBatches(): Promise<BatchRecord[]> {
  return cachedRead("batches", async () => {
    const result = await requestSheets("list");
    return (result.batches ?? []).filter((batch) => {
      const inputChicks = Number(batch?.inputChicks);
      return Boolean(
        batch
        && String(batch.inputDate ?? "").trim()
        && String(batch.farmerName ?? "").trim()
        && String(batch.batchNumber ?? "").trim()
        && String(batch.brand ?? "").trim()
        && batch.inputChicks !== null
        && batch.inputChicks !== undefined
        && Number.isFinite(inputChicks)
        && inputChicks > 0
      );
    });
  });
}

export async function listSheetCatchingBreakdown(): Promise<CatchingBreakdownRow[]> {
  return cachedRead("catching-breakdown", async () => {
    const result = await requestSheets("breakdownList");
    return result.breakdownRows ?? [];
  });
}

export async function listSheetKpiSummary(): Promise<KpiSummaryRow[]> {
  return cachedRead("kpi-summary", async () => {
    const result = await requestSheets("kpiSummaryList");
    return result.kpiSummaryRows ?? [];
  });
}

export async function getSheetKpiDashboard(month = ""): Promise<{
  month: string;
  rows: KpiSummaryRow[];
  standards: KpiStandards;
  summaries: KpiBatchPassSummaries;
}> {
  return cachedRead(`kpi-dashboard:${month || "latest"}`, async () => {
    const result = await requestSheets("kpiDashboard", undefined, month ? { month } : undefined);
    if (!result.kpiSummaryRows || !result.kpiStandards || !result.kpiBatchPassSummaries) {
      throw new Error("Database did not return the complete KPI dashboard data.");
    }
    return {
      month: result.month ?? "",
      rows: result.kpiSummaryRows,
      standards: result.kpiStandards,
      summaries: result.kpiBatchPassSummaries,
    };
  });
}

export async function getSheetKpiStandards(): Promise<KpiStandards> {
  return cachedRead("kpi-standards", async () => {
    const result = await requestSheets("kpiStandardsGet");
    return result.kpiStandards ?? {
      fcr: { standard: null, active: true },
      averageWeight: { standard: null, active: true },
      mortalityRate: { standard: null, active: true },
      pefPassRate: { standard: null, active: true },
    };
  });
}

// Upserts the monthly KPI results (one row per department + month + KPI) into the KPI results sheet.
export async function saveSheetKpiResults(rows: object[]): Promise<void> {
  await requestSheets("kpiResultsSave", undefined, { rows });
}

export async function saveSheetKpiStatus(metricKey: KpiStandardKey, active: boolean): Promise<KpiStandards> {
  const result = await requestSheets("kpiStatusSave", undefined, { metricKey, active });
  if (!result.kpiStandards) throw new Error("Database did not return the saved KPI standards.");
  invalidateReadCache();
  return result.kpiStandards;
}

export async function saveSheetKpiStandard(metricKey: KpiStandardKey, standard: number): Promise<KpiStandards> {
  const result = await requestSheets("kpiStandardSave", undefined, { metricKey, standard });
  if (!result.kpiStandards) throw new Error("Database did not return the saved KPI standards.");
  invalidateReadCache();
  return result.kpiStandards;
}

export async function listSheetKpiBatchPassSummaries(month: string): Promise<KpiBatchPassSummaries> {
  return cachedRead(`kpi-batch-summary:${month}`, async () => {
    const result = await requestSheets("kpiBatchPassSummaryList", undefined, { month });
    if (!result.kpiBatchPassSummaries) throw new Error("Database did not return the batch pass summaries.");
    return result.kpiBatchPassSummaries;
  });
}

export async function createSheetBatch(batch: Omit<BatchRecord, "id">): Promise<BatchRecord> {
  const result = await requestSheets("create", { ...batch, id: "" });
  if (!result.batch) throw new Error("Database did not return the saved batch.");
  invalidateReadCache();
  return result.batch;
}

export async function updateSheetBatch(batch: Pick<BatchRecord, "id" | "catchingDate" | "catchingBirds" | "mortalityBird" | "mortalityRate" | "fcr" | "netWeight" | "averageWeight" | "feedBagsPer1000" | "totalFeedBagQuantity">): Promise<BatchRecord | null> {
  const result = await requestSheets("update", batch);
  invalidateReadCache();
  return result.batch ?? null;
}

export async function listSheetCatchingVerify(): Promise<{ rows: CatchingVerifyRow[]; verifiedKeys: string[] }> {
  // Not cached: verification status must always be current.
  const result = await requestSheets("catchingVerifyList");
  return { rows: result.verifyRows ?? [], verifiedKeys: result.verifiedKeys ?? [] };
}

export type CatchingVerifyEdit = Partial<Pick<CatchingVerifyRow, "date" | "billNo" | "customerName" | "totalNob" | "totalWeight" | "totalPrice" | "totalAmount">>;

export async function saveSheetCatchingVerified(keys: string[], edits: Record<string, CatchingVerifyEdit> = {}): Promise<{ saved: number; skipped: number; verifiedKeys: string[] }> {
  const result = await requestSheets("catchingVerifySave", undefined, { keys, edits });
  invalidateReadCache();
  return { saved: result.saved ?? 0, skipped: result.skipped ?? 0, verifiedKeys: result.verifiedKeys ?? [] };
}

/** Rows saved to the VerifiedCatching tab (checked, and corrected where needed). */
export async function listSheetVerifiedCatching(): Promise<CatchingVerifyRow[]> {
  return cachedRead("verified-catching", async () => {
    const result = await requestSheets("verifiedList");
    return result.verifyRows ?? [];
  });
}
