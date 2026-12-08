import { z } from "zod";
import { NextResponse } from "next/server";
import { withError } from "@/utils/middleware";
import { isValidInternalApiKey } from "@/utils/internal-api";
import { reconcileOutlookAccount } from "@/utils/outlook/reconcile";
export const maxDuration = 300;
const body = z.object({ emailAccountId: z.string().min(1) });
export const POST = withError("outlook/reconcile", async (request) => {
  if (!isValidInternalApiKey(request.headers, request.logger))
    return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  const parsed = body.safeParse(await request.json());
  if (!parsed.success)
    return NextResponse.json({ error: "Invalid account" }, { status: 400 });
  return NextResponse.json(
    await reconcileOutlookAccount(parsed.data.emailAccountId, request.logger),
  );
});
