import { getCurrentUser } from "@/lib/auth";
import { buildCatchingReports } from "@/lib/catching-reports";

export async function GET() {
  if (!await getCurrentUser()) return Response.json({ error: "Please sign in to continue." }, { status: 401 });

  try {
    return Response.json({ reports: await buildCatchingReports() });
  } catch (error) {
    console.error("Failed to build Input vs Catching Breakdown report", error);
    const message = error instanceof Error ? error.message : "";
    if (message.startsWith("Database")) return Response.json({ error: message }, { status: 502 });
    return Response.json({ error: "Could not load data for the Input vs Catching Breakdown report." }, { status: 500 });
  }
}
