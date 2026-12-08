import { NextResponse } from "next/server";
import { withError } from "@/utils/middleware";
import { isValidInternalApiKey } from "@/utils/internal-api";
import { webhookBodySchema } from "@/utils/webhook/outlook/types";
import { processNotificationsAsync } from "@/utils/webhook/outlook/process-notifications";

export const maxDuration = 300;
export const POST = withError("outlook/webhook/process", async (request) => {
  if (!isValidInternalApiKey(request.headers, request.logger)) {
    return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  }
  const result = webhookBodySchema.safeParse(await request.json());
  if (!result.success)
    return NextResponse.json(
      { error: "Invalid notification" },
      { status: 400 },
    );
  await processNotificationsAsync(
    result.data.value,
    request.logger,
    new Set(),
    true,
  );
  return NextResponse.json({ processed: true });
});
