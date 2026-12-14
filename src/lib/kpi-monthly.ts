import type { BatchRecord } from "@/app/batch-store";
import type { CatchingBreakdownRow, KpiStandardKey, KpiStandards } from "@/lib/google-sheets";

// Monthly KPI results, calculated exactly like the four breakdown pages so the
// KPI card and its breakdown always show the same number.
export type CatchingReport = { batch: BatchRecord; breakdownRows: CatchingBreakdownRow[] };
export type MonthlyKpiResults = Record<KpiStandardKey, number | null>;

function num(value: unknown): number | null {
  if (value === null || value === undefined || value === "") return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

function breakdownAge(rows: CatchingBreakdownRow[]) {
  let ageTimesNob = 0;
  let ageWeight = 0;
  let birds = 0;
  for (const row of rows) {
    const age = num(row.age);
    const nob = num(row.totalNob);
    if (nob === null || nob <= 0) continue;
    birds += nob;
    if (age === null || age < 0) continue;
    const supplied = num(row.ageTotalNob);
    ageTimesNob += supplied !== null && supplied > 0 ? supplied : age * nob;
    ageWeight += nob;
  }
  return ageWeight > 0 ? { averageAge: ageTimesNob / ageWeight, ageNob: ageWeight, catchingBirds: birds } : null;
}

export function computeMonthlyKpiResults(reports: CatchingReport[], month: string): MonthlyKpiResults {
  const inMonth = reports.filter(({ batch }) => String(batch.batchNumber ?? "").trim() !== ""
    && Boolean(batch.catchingDate) && String(batch.catchingDate).slice(0, 7) === month);

  let fcrNum = 0, fcrDen = 0;
  let awNum = 0, awDen = 0;
  let mortality = 0, mortalityInput = 0;
  const pef = { input: 0, birds: 0, weightBirds: 0, netWeight: 0, fcrWeight: 0, ageNob: 0, ageTimesNob: 0 };

  for (const { batch, breakdownRows } of inMonth) {
    const fcr = num(batch.fcr);
    const netWeight = num(batch.netWeight);
    if (fcr !== null && netWeight !== null && netWeight > 0) { fcrNum += fcr * netWeight; fcrDen += netWeight; }

    const catchingBirdsRaw = num(batch.catchingBirds);
    // Average Weight = total net weight of the month / total catching birds of the month.
    if (netWeight !== null && netWeight > 0 && catchingBirdsRaw !== null && catchingBirdsRaw > 0) { awNum += netWeight; awDen += catchingBirdsRaw; }

    const input = num(batch.inputChicks);
    const dead = num(batch.mortalityBird);
    if (input !== null && input > 0 && dead !== null) { mortality += dead; mortalityInput += input; }

    const age = breakdownAge(breakdownRows ?? []);
    const birds = catchingBirdsRaw ?? age?.catchingBirds ?? null;
    if (input !== null && input > 0 && birds !== null && birds > 0
      && fcr !== null && fcr > 0 && netWeight !== null && netWeight > 0 && age !== null && age.ageNob > 0 && age.averageAge > 0) {
      // Weight = net weight / catching birds; age is weighted by the batch's catching birds (same count as livability).
      pef.input += input; pef.birds += birds; pef.weightBirds += netWeight;
      pef.netWeight += netWeight; pef.fcrWeight += fcr * netWeight;
      pef.ageNob += birds; pef.ageTimesNob += age.averageAge * birds;
    }
  }

  const livability = pef.input > 0 ? pef.birds / pef.input * 100 : null;
  const pefWeight = pef.birds > 0 ? pef.weightBirds / pef.birds : null;
  const pefAge = pef.ageNob > 0 ? pef.ageTimesNob / pef.ageNob : null;
  const pefFcr = pef.netWeight > 0 ? pef.fcrWeight / pef.netWeight : null;
  const pefValue = livability !== null && pefWeight !== null && pefAge !== null && pefFcr !== null && pefFcr > 0
    ? livability * pefWeight * 100 / (pefAge * pefFcr) : null;

  return {
    fcr: fcrDen > 0 ? fcrNum / fcrDen : null,
    averageWeight: awDen > 0 ? awNum / awDen : null,
    mortalityRate: mortalityInput > 0 ? mortality / mortalityInput * 100 : null,
    pefPassRate: pefValue !== null && Number.isFinite(pefValue) ? pefValue : null,
  };
}

// ---- Rows saved to the shared KPI results sheet -------------------------------------------

export const KPI_DEPARTMENT_NAME = "Extension";

const KPI_DEFINITIONS: { key: KpiStandardKey; no: string; name: string; digits: number; unit: string; direction: "lower" | "higher" }[] = [
  { key: "fcr", no: "KPI 01", name: "Feed Conversion Ratio", digits: 3, unit: "", direction: "lower" },
  { key: "averageWeight", no: "KPI 02", name: "Average Weight", digits: 2, unit: " kg", direction: "higher" },
  { key: "mortalityRate", no: "KPI 03", name: "Mortality Rate", digits: 2, unit: "%", direction: "lower" },
  { key: "pefPassRate", no: "KPI 04", name: "Production Efficiency Factor", digits: 2, unit: "", direction: "higher" },
];

export type KpiResultRow = {
  department: string;
  monthKey: string;
  month: string;
  kpiNo: string;
  kpiName: string;
  value: number | null;
  standard: string;
  status: "Active" | "Inactive";
};

export function kpiMonthLabel(month: string) {
  const [year, monthNumber] = month.split("-").map(Number);
  return new Intl.DateTimeFormat("en", { month: "long", year: "numeric", timeZone: "UTC" })
    .format(new Date(Date.UTC(year, monthNumber - 1, 1)));
}

export function buildKpiResultRows(reports: CatchingReport[], month: string, standards: KpiStandards): KpiResultRow[] {
  const results = computeMonthlyKpiResults(reports, month);
  return KPI_DEFINITIONS.map((definition) => {
    const raw = standards[definition.key]?.standard ?? null;
    // Percent-formatted standards are stored as fractions (0.04 means 4%).
    const standard = raw !== null && definition.key === "mortalityRate" && raw <= 1 ? raw * 100 : raw;
    const standardText = standard === null ? "" : `${definition.direction === "lower" ? "≤" : "≥"} ${standard.toLocaleString("en", {
      minimumFractionDigits: definition.key === "mortalityRate" ? definition.digits : 0,
      maximumFractionDigits: definition.digits,
    })}${definition.unit}`;
    const value = results[definition.key];
    return {
      department: KPI_DEPARTMENT_NAME,
      monthKey: month,
      month: kpiMonthLabel(month),
      kpiNo: definition.no,
      kpiName: definition.name,
      value: value === null ? null : Math.round(value * 10000) / 10000,
      standard: standardText,
      status: standards[definition.key]?.active === false ? "Inactive" : "Active",
    };
  });
}
