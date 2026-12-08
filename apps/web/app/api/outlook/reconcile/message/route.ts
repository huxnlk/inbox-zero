import { z } from "zod";
import { NextResponse } from "next/server";
import { withError } from "@/utils/middleware";
import { isValidInternalApiKey } from "@/utils/internal-api";
import { processHistoryForUser } from "@/utils/webhook/outlook/process-history";
import { getWebhookEmailAccount } from "@/utils/webhook/validate-webhook-account";
export const maxDuration = 300;
const body = z.object({
  emailAccountId: z.string().min(1),
  messageId: z.string().min(1),
  recovery: z.boolean(),
});
export const POST = withError("outlook/reconcile/message", async (request) => {
  if (!isValidInternalApiKey(request.headers, request.logger))
    return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  const parsed = body.safeParse(await request.json());
  if (!parsed.success)
    return NextResponse.json({ error: "Invalid message" }, { status: 400 });
  const account = await getWebhookEmailAccount(
    { id: parsed.data.emailAccountId },
    request.logger,
  );
  await processHistoryForUser({
    preloadedEmailAccount: account,
    resourceData: { id: parsed.data.messageId },
    retryOnFailure: true,
    recovery: parsed.data.recovery,
    logger: request.logger,
  });
  return NextResponse.json({ processed: true });
});
