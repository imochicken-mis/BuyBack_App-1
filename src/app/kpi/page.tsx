"use client";

import { useEffect, useMemo, useRef, useState, type FormEvent, type KeyboardEvent, type MouseEvent } from "react";
import { useRouter } from "next/navigation";
import Image from "next/image";
import fcrImage from "../../../public/images/kpi/fcr.png";
import averageWeightImage from "../../../public/images/kpi/average-weight.png";
import mortalityRateImage from "../../../public/images/kpi/mortality-rate.png";
import pefPassRateImage from "../../../public/images/kpi/pef-pass-rate.png";
import { Activity, AlertCircle, CalendarDays, Gauge, Pencil, Scale, Target, TrendingUp, X } from "lucide-react";
import AppSidebar from "../components/app-sidebar";
import AnimatedNumber from "../components/animated-number";
import LogoutButton from "../components/logout-button";
import { ThemeSwitcher } from "../components/theme-provider";
import { computeMonthlyKpiResults, type CatchingReport, type MonthlyKpiResults } from "@/lib/kpi-monthly";
import type { KpiStandardKey, KpiStandards, KpiSummaryRow } from "@/lib/google-sheets";
import CopyrightFooter from "../components/copyright-footer";

const emptyStandards: KpiStandards = {
  fcr: { standard: null },
  averageWeight: { standard: null },
  mortalityRate: { standard: null },
  pefPassRate: { standard: null },
};
function KpiSkeleton() {
  return (
    <div className="kpi-grid" role="status" aria-label="Loading monthly KPI data">
      {[0, 1, 2, 3].map((index) => (
        <div className="kpi-card kpi-skeleton" key={index} style={{ "--i": index } as React.CSSProperties} aria-hidden="true">
          <span className="kpi-skel kpi-skel-icon" />
          <span className="kpi-skel kpi-skel-line kpi-skel-title" />
          <span className="kpi-skel kpi-skel-line kpi-skel-sub" />
          <span className="kpi-skel kpi-skel-value" />
          <span className="kpi-skel kpi-skel-line kpi-skel-badge" />
          <span className="kpi-skel kpi-skel-donut" />
        </div>
      ))}
      <span className="sr-only">Loading monthly KPI data…</span>
    </div>
  );
}

type KpiMetricDefinition = {
  key: KpiStandardKey;
  label: string;
  image: typeof fcrImage;
  icon: typeof Gauge;
};

// How each card's monthly result is shown and compared with its Standard (same rules as the breakdown pages).
const resultRules: Record<KpiStandardKey, { digits: number; unit: string; direction: "lower" | "higher" }> = {
  fcr: { digits: 3, unit: "", direction: "lower" },
  averageWeight: { digits: 2, unit: " kg", direction: "higher" },
  mortalityRate: { digits: 2, unit: "%", direction: "lower" },
  pefPassRate: { digits: 2, unit: "", direction: "higher" },
};

const metrics: KpiMetricDefinition[] = [
  { key: "fcr", label: "FEED CONVERSION RATIO", image: fcrImage, icon: Gauge },
  { key: "averageWeight", label: "AVERAGE WEIGHT", image: averageWeightImage, icon: Scale },
  { key: "mortalityRate", label: "MORTALITY", image: mortalityRateImage, icon: Activity },
  { key: "pefPassRate", label: "PRODUCTION EFFICIENCY FACTOR", image: pefPassRateImage, icon: TrendingUp },
];

function monthLabel(month: string) {
  const [year, monthNumber] = month.split("-").map(Number);
  return new Intl.DateTimeFormat("en", { month: "long", year: "numeric", timeZone: "UTC" })
    .format(new Date(Date.UTC(year, monthNumber - 1, 1)));
}


export default function KpiPage() {
  const router = useRouter();
  const [rows, setRows] = useState<KpiSummaryRow[]>([]);
  const [selectedMonth, setSelectedMonth] = useState("");
  const [error, setError] = useState("");
  const [isLoading, setIsLoading] = useState(true);
  const [standards, setStandards] = useState<KpiStandards>(emptyStandards);
  const [batchPassRefresh, setBatchPassRefresh] = useState(0);
  const hasLoadedOnce = useRef(false);
  const selectedMonthRef = useRef("");
  const [editingMetric, setEditingMetric] = useState<KpiStandardKey | null>(null);
  const [standardInput, setStandardInput] = useState("");
  const [isSavingStandard, setIsSavingStandard] = useState(false);
  const [standardSaveError, setStandardSaveError] = useState("");
  const [togglingMetric, setTogglingMetric] = useState<KpiStandardKey | null>(null);
  const [statusError, setStatusError] = useState("");
  const [catchingReports, setCatchingReports] = useState<CatchingReport[] | null>(null);
  const [reportsFailed, setReportsFailed] = useState(false);

  useEffect(() => { selectedMonthRef.current = selectedMonth; }, [selectedMonth]);

  // First load, and reload after a standard is saved: month list, standards and the current month's donuts.
  useEffect(() => {
    let active = true;
    const month = selectedMonthRef.current;
    const query = month ? `?month=${encodeURIComponent(month)}` : "";
    setError("");
    if (!hasLoadedOnce.current) setIsLoading(true);
    fetch(`/api/reports/kpi${query}`, { cache: "no-store" })
      .then(async (response) => {
        const result = await response.json();
        if (!response.ok) throw new Error(result.error ?? "Could not load KPI data.");
        if (active) {
          const loadedRows = Array.isArray(result.rows) ? result.rows as KpiSummaryRow[] : [];
          const sortedRows = loadedRows.sort((a, b) => b.month.localeCompare(a.month));
          const resolvedMonth = String(result.month ?? month);
          setRows(sortedRows);
          setStandards({ ...emptyStandards, ...(result.standards ?? {}) });
          hasLoadedOnce.current = true;
          setSelectedMonth((current) => current || resolvedMonth || sortedRows[0]?.month || "");
        }
      })
      .catch((reason: unknown) => {
        if (active) setError(reason instanceof Error ? reason.message : "Could not load KPI data.");
      })
      .finally(() => { if (active) setIsLoading(false); });
    return () => { active = false; };
  }, [batchPassRefresh]);

  // Monthly results (weighted FCR, weighted average weight, monthly mortality, monthly PEF) come from the batch records.
  useEffect(() => {
    let active = true;
    fetch("/api/reports/catching-breakdown", { cache: "no-store" })
      .then(async (response) => {
        const result = await response.json();
        if (!response.ok) throw new Error(result.error ?? "Could not load batch records.");
        if (active) setCatchingReports(Array.isArray(result.reports) ? result.reports as CatchingReport[] : []);
      })
      .catch(() => { if (active) setReportsFailed(true); });
    return () => { active = false; };
  }, [batchPassRefresh]);

  const monthlyResults = useMemo<MonthlyKpiResults | null>(
    () => catchingReports && selectedMonth ? computeMonthlyKpiResults(catchingReports, selectedMonth) : null,
    [catchingReports, selectedMonth],
  );

  // Save the month's calculated KPIs to the KPI results sheet once the page has its data
  // (again whenever a standard or Active/Inactive status changes).
  const savedKpiKey = useRef("");
  const standardsSignature = JSON.stringify(standards);
  useEffect(() => {
    if (!monthlyResults || !selectedMonth || isLoading) return;
    const saveKey = `${selectedMonth}|${standardsSignature}`;
    if (savedKpiKey.current === saveKey) return;
    savedKpiKey.current = saveKey;
    fetch("/api/reports/kpi/results", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ month: selectedMonth }),
    }).then((response) => { if (!response.ok) savedKpiKey.current = ""; }).catch(() => { savedKpiKey.current = ""; });
  }, [monthlyResults, selectedMonth, standardsSignature, isLoading]);

  const selectedRow = useMemo(() => rows.find((row) => row.month === selectedMonth), [rows, selectedMonth]);
  const editingMetricDetails = metrics.find((metric) => metric.key === editingMetric);

  async function toggleActive(metricKey: KpiStandardKey, next: boolean) {
    if (togglingMetric) return;
    const previous = standards[metricKey].active !== false;
    setTogglingMetric(metricKey);
    setStatusError("");
    // Show the change immediately; it is rolled back if saving to the sheet fails.
    setStandards((current) => ({ ...current, [metricKey]: { ...current[metricKey], active: next } }));
    try {
      const response = await fetch("/api/reports/kpi/standards", {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ metricKey, active: next }),
      });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error ?? "Could not save the status.");
      setStandards((current) => ({ ...current, [metricKey]: { ...current[metricKey], active: result.standards?.[metricKey]?.active !== false } }));
    } catch (reason) {
      setStandards((current) => ({ ...current, [metricKey]: { ...current[metricKey], active: previous } }));
      setStatusError(reason instanceof Error ? reason.message : "Could not save the status.");
    } finally {
      setTogglingMetric(null);
    }
  }

  function openStandardEditor(metricKey: KpiStandardKey) {
    const current = standards[metricKey];
    setStandardInput(current.standard === null ? "" : String(current.standard));
    setStandardSaveError("");
    setEditingMetric(metricKey);
  }

  async function saveStandard(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!editingMetric) return;
    const value = Number(standardInput);
    if (!Number.isFinite(value) || value < 0) {
      setStandardSaveError("Enter a valid standard of 0 or higher.");
      return;
    }
    setIsSavingStandard(true);
    setStandardSaveError("");
    try {
      const response = await fetch("/api/reports/kpi/standards", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ metricKey: editingMetric, standard: value }),
      });
      const result = await response.json();
      if (!response.ok) throw new Error(result.error ?? "Could not save the KPI standard.");
      setStandards({ ...emptyStandards, ...result.standards });
      setBatchPassRefresh((current) => current + 1);
      setEditingMetric(null);
    } catch (reason) {
      setStandardSaveError(reason instanceof Error ? reason.message : "Could not save the KPI standard.");
    } finally {
      setIsSavingStandard(false);
    }
  }

  return (
    <div className="app-shell">
      <AppSidebar />
      <main className="main-area">
        <header className="topbar">
          <div className="breadcrumb"><span>Workspace</span><span className="crumb-separator">/</span><strong>Key Performance Indicator</strong></div>
          <div className="topbar-actions"><ThemeSwitcher /><div className="user-chip"><div className="user-avatar">U</div><span>Extension Department</span></div><LogoutButton /></div>
        </header>

        <div className="page-content kpi-page-content">
          <div className="kpi-page-heading">
            <div><div className="eyebrow">MONTHLY PERFORMANCE</div><h1>Key Performance Indicator</h1><p className="page-subtitle">Monthly Key Performance Indicator results from the database.</p></div>
            <label className="kpi-month-picker" htmlFor="kpi-month"><span><CalendarDays className="icon" aria-hidden /> Month</span>
              <select id="kpi-month" value={selectedMonth} onChange={(event) => setSelectedMonth(event.target.value)} disabled={!rows.length}>
                {rows.map((row) => <option key={row.month} value={row.month}>{monthLabel(row.month)}</option>)}
                {!rows.length && <option value="">No months available</option>}
              </select>
            </label>
          </div>

          {error && <div className="kpi-error" role="alert"><AlertCircle className="icon" aria-hidden />{error}</div>}
          {statusError && <div className="kpi-error" role="alert"><AlertCircle className="icon" aria-hidden />{statusError}</div>}
          {isLoading ? <KpiSkeleton />
            : !error && !selectedRow ? <div className="kpi-state"><strong>No monthly Key Performance Indicator data</strong><span>Add a month and its values to the database.</span></div>
              : selectedRow && <section className="kpi-grid" aria-label={`${monthLabel(selectedRow.month)} Key Performance Indicator results`}>
                {metrics.map(({ key, label, image, icon: Icon }, index) => {
                  const rule = resultRules[key];
                  const result = monthlyResults ? monthlyResults[key] : null;
                  const rawStandard = standards[key].standard;
                  // Percent-formatted standards are stored as fractions (0.04 means 4%).
                  const standard = rawStandard !== null && key === "mortalityRate" && rawStandard <= 1 ? rawStandard * 100 : rawStandard;
                  const achieved = result !== null && standard !== null
                    ? rule.direction === "lower" ? result <= standard : result >= standard
                    : null;
                  const cardStatus = achieved === null ? "" : achieved ? " kpi-card-achieved" : " kpi-card-not-achieved";
                  // Achievement of the KPI against its own Standard, capped at 100% for the ring.
                  const achievement = result === null || standard === null || standard <= 0 ? null
                    : rule.direction === "lower" ? (result <= 0 ? 200 : Math.min(200, standard / result * 100)) : Math.min(200, result / standard * 100);
                  const standardText = standard === null ? "Not set" : `${rule.direction === "lower" ? "≤" : "≥"} ${standard.toLocaleString("en", { minimumFractionDigits: key === "mortalityRate" ? rule.digits : 0, maximumFractionDigits: rule.digits })}${rule.unit}`;
                  const resultText = (n: number) => `${n.toFixed(rule.digits)}${rule.unit}`;
                  const isActive = standards[key].active !== false;
                  const openMetricBreakdown = key === "fcr" || key === "averageWeight" || key === "mortalityRate" || key === "pefPassRate";
                  const breakdownRoute = key === "fcr" ? "fcr-breakdown" : key === "averageWeight" ? "average-weight-breakdown" : key === "mortalityRate" ? "mortality-breakdown" : "pef-breakdown";
                  function navigateToMetricBreakdown() {
                    if (openMetricBreakdown && selectedMonth) router.push(`/kpi/${breakdownRoute}?month=${encodeURIComponent(selectedMonth)}`);
                  }
                  function onCardClick(event: MouseEvent<HTMLElement>) {
                    if (event.target instanceof Element && event.target.closest("button")) return;
                    navigateToMetricBreakdown();
                  }
                  function onCardKeyDown(event: KeyboardEvent<HTMLElement>) {
                    if (!openMetricBreakdown || event.target !== event.currentTarget || (event.key !== "Enter" && event.key !== " ")) return;
                    event.preventDefault();
                    navigateToMetricBreakdown();
                  }
                  return <article
                    style={{ "--i": index } as React.CSSProperties}
                    className={`kpi-card kpi-card-enter kpi-card-${index + 1}${cardStatus}${openMetricBreakdown ? " kpi-card-clickable" : ""}`}
                    key={key}
                    role={openMetricBreakdown ? "link" : undefined}
                    tabIndex={openMetricBreakdown ? 0 : undefined}
                    aria-label={openMetricBreakdown ? `Open ${label} breakdown for ${monthLabel(selectedRow.month)}` : undefined}
                    onClick={openMetricBreakdown ? onCardClick : undefined}
                    onKeyDown={openMetricBreakdown ? onCardKeyDown : undefined}
                  >
                    <div className="kpi-card-toggle-row">
                      <button
                        className={`kpi-toggle${isActive ? " kpi-toggle-on" : ""}${achieved === null ? "" : achieved ? " kpi-toggle-ok" : " kpi-toggle-miss"}`}
                        type="button"
                        role="switch"
                        aria-checked={isActive}
                        aria-label={`${label} status: ${isActive ? "Active" : "Inactive"}`}
                        title={isActive ? "Active - click to make Inactive" : "Inactive - click to make Active"}
                        disabled={togglingMetric !== null}
                        onClick={() => toggleActive(key, !isActive)}
                      >
                        <span className="kpi-toggle-track"><span className="kpi-toggle-thumb" /></span>
                      </button>
                    </div>
                    <div className="kpi-card-top">
                      <div className="kpi-card-icon"><Icon className="icon" aria-hidden /></div>
                    </div>
                    <div className="kpi-card-art">
                      <Image className="kpi-card-image" src={image} alt="" width={88} height={88} aria-hidden />
                    </div>
                    <h2>{label}</h2>
                    <div className="kpi-card-value">{result === null ? (reportsFailed ? "No Data" : monthlyResults === null && !reportsFailed ? "…" : "No Data") : <AnimatedNumber key={`${selectedRow.month}-${key}`} value={result} delay={index * 110 + 250} render={resultText} />}</div>
                    <div className="kpi-card-standard-row">
                      <span className={`kpi-status-badge${achieved === null ? " kpi-result-pending" : achieved ? " kpi-result-achieved" : " kpi-result-not-achieved"}`}>
                        {achieved === null ? standard === null ? "Set standard" : monthlyResults === null && !reportsFailed ? "Loading" : "No data" : achieved ? "Achieved" : "Not Achieved"}
                      </span>
                      <div className="kpi-standard-value"><span>STANDARD</span><strong>{standardText}</strong></div>
                    </div>
                    <div className="kpi-card-donut-section" style={{ display: "grid", justifyItems: "center", gap: 9, margin: "4px 0 12px" }} aria-label={achievement === null ? `Achievement for ${label} is not available` : `${label} achievement is ${achievement.toFixed(0)} percent of its standard`}>
                      <div key={achievement === null ? "pending" : "ready"} className={`kpi-donut ${achievement === null ? (monthlyResults === null && !reportsFailed ? "kpi-donut-loading" : "kpi-donut-empty") : `kpi-donut-animated kpi-donut-achv ${achieved ? "kpi-donut-achieved" : "kpi-donut-missed"}${achievement > 100 ? " kpi-donut-over" : ""}`}`} style={{ "--pass-deg": `${achievement === null ? 0 : Math.min(100, achievement) * 3.6}deg`, "--over-deg": `${achievement === null ? 0 : Math.max(0, achievement - 100) * 3.6}deg`, "--donut-delay": `${index * 110 + 350}ms`, width: "clamp(84px, 8vw, 98px)", height: "clamp(84px, 8vw, 98px)", minWidth: 84, minHeight: 84, flex: "none", position: "relative", display: "grid", placeItems: "center", borderRadius: "50%" } as React.CSSProperties} aria-hidden="true">
                        <span className="kpi-donut-hole" style={{ position: "absolute", inset: "11.5%", display: "grid", placeItems: "center", border: "1px solid var(--border)", borderRadius: "50%", background: "var(--hole-bg, var(--surface))", boxShadow: "inset 0 1px 5px rgba(0, 20, 55, .08)", color: "var(--text)", fontFamily: "var(--font-display), sans-serif", fontSize: "clamp(13px, 1.3vw, 16px)", fontWeight: 850, fontVariantNumeric: "tabular-nums" }}>
                          {achievement !== null ? <AnimatedNumber key={`${selectedRow.month}-${key}-achv`} value={achievement} duration={900} delay={index * 110 + 350} render={(n) => `${achieved ? Math.round(n) : Math.min(99, Math.floor(n))}%`} /> : <span className="kpi-donut-wait">{monthlyResults === null && !reportsFailed ? "…" : "—"}</span>}
                        </span>
                      </div>
                      <div className="kpi-donut-legend"><span>Achievement vs Standard</span></div>
                    </div>
                    <div className="kpi-card-footer">
                      <span className="kpi-month-tag">{monthLabel(selectedRow.month)}</span>
                      <span className="kpi-footer-actions">
                        <button className="kpi-edit-button" type="button" aria-label={`Edit ${label} standard`} title={`Edit ${label} standard`} onClick={() => openStandardEditor(key)}><Pencil className="icon" aria-hidden /></button>
                      </span>
                    </div>
                  </article>;
                })}
              </section>}
        </div>
        {editingMetricDetails && <div className="kpi-modal-backdrop" onMouseDown={(event) => { if (event.target === event.currentTarget && !isSavingStandard) setEditingMetric(null); }}>
          <section className="kpi-standard-modal" role="dialog" aria-modal="true" aria-labelledby="kpi-standard-title">
            <button className="kpi-modal-close" type="button" aria-label="Close" onClick={() => setEditingMetric(null)} disabled={isSavingStandard}><X className="icon" aria-hidden /></button>
            <div className="kpi-modal-heading">
              <span className="kpi-modal-icon"><Target className="icon" aria-hidden /></span>
              <div><div className="eyebrow">MONTHLY KEY PERFORMANCE INDICATOR TARGET</div><h2 id="kpi-standard-title">Set {editingMetricDetails.label} standard</h2></div>
            </div>
            <div className="kpi-standard-rule"><span className="kpi-rule-check">✓</span><div><strong>Batch pass rule</strong><span>{resultRules[editingMetricDetails.key].direction === "lower" ? "A batch passes when its value is at or below the Standard." : "A batch passes when its value is at or above the Standard."}</span></div></div>
            <form onSubmit={saveStandard}>
              <div className="kpi-modal-two-fields">
                <label className="field-group" htmlFor="kpi-standard-input"><span className="field-label">Standard</span>
                  <div className="kpi-standard-input-wrap">
                    <input id="kpi-standard-input" type="number" min="0" step="any" value={standardInput} onChange={(event) => setStandardInput(event.target.value)} autoFocus required />
                  </div>
                </label>
              </div>
              <p className="kpi-modal-scope">This standard is used to check the selected month and other months.</p>
              {standardSaveError && <div className="form-error" role="alert">{standardSaveError}</div>}
              <div className="kpi-modal-actions">
                <button className="secondary-button" type="button" onClick={() => setEditingMetric(null)} disabled={isSavingStandard}>Cancel</button>
                <button className="primary-button" type="submit" disabled={isSavingStandard}>{isSavingStandard ? "Saving…" : "Save standard"}</button>
              </div>
            </form>
          </section>
        </div>}
        <CopyrightFooter />
      </main>
    </div>
  );
}
