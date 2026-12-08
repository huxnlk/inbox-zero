import { NextResponse } from "next/server";
import { withError } from "@/utils/middleware";
import { isValidInternalApiKey } from "@/utils/internal-api";
import { getOutlookAutomationHealth } from "@/utils/outlook/automation-health";
export const GET = withError("outlook/automation-health", async (request) => {
  if (!isValidInternalApiKey(request.headers, request.logger))
    return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  const health = await getOutlookAutomationHealth();
  return NextResponse.json(health, {
    status: health.status === "healthy" ? 200 : 503,
  });
});
