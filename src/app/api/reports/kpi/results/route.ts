import { getCurrentUser } from "@/lib/auth";
import { buildCatchingReports } from "@/lib/catching-reports";
import { getSheetKpiStandards, saveSheetKpiResults } from "@/lib/google-sheets";
import { buildKpiResultRows } from "@/lib/kpi-monthly";

// Calculates the month's KPIs on the server and saves them to the KPI results sheet.
export async function POST(request: Request) {
  if (!await getCurrentUser()) return Response.json({ error: "Please sign in to continue." }, { status: 401 });
  try {
    const body = await request.json();
    const month = String(body.month ?? "");
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) return Response.json({ error: "Choose a valid KPI month." }, { status: 400 });
    const [reports, standards] = await Promise.all([buildCatchingReports(), getSheetKpiStandards()]);
    const rows = buildKpiResultRows(reports, month, standards);
    await saveSheetKpiResults(rows);
    return Response.json({ saved: rows.length });
  } catch (error) {
    console.error("Failed to save KPI results to Google Sheets", error);
    const message = error instanceof Error ? error.message : "";
    if (message.startsWith("Database")) return Response.json({ error: message }, { status: 502 });
    return Response.json({ error: "Could not save the KPI results." }, { status: 500 });
  }
}
