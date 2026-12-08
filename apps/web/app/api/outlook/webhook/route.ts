import { after, NextResponse } from "next/server";
import { withError } from "@/utils/middleware";
import { processNotificationsAsync } from "@/utils/webhook/outlook/process-notifications";
import { enqueueBullmqHttpJob } from "@/utils/queue/bullmq";
import { getQueueBackend } from "@/utils/queue/backend";
import { env } from "@/env";
import {
  webhookBodySchema,
  type OutlookWebhookNotification,
} from "@/utils/webhook/outlook/types";
import { runWithBackgroundLoggerFlush } from "@/utils/logger-flush";

export const maxDuration = 300;

export const POST = withError("outlook/webhook", async (request) => {
  const searchParams = new URL(request.url).searchParams;
  const validationToken = searchParams.get("validationToken");

  const logger = request.logger;

  if (validationToken) {
    logger.info("Received validation request", { validationToken });
    return new NextResponse(validationToken, {
      headers: { "Content-Type": "text/plain" },
    });
  }

  const rawBody = await request.json();

  const parseResult = webhookBodySchema.safeParse(rawBody);

  if (!parseResult.success) {
    logger.error("Invalid webhook payload", {
      body: rawBody,
      errors: parseResult.error.issues,
    });
    return NextResponse.json(
      {
        error: "Invalid webhook payload",
        details: parseResult.error.issues,
      },
      { status: 400 },
    );
  }

  const body = parseResult.data;

  // Validate clientState for security (verify webhook is from Microsoft)
  const expectedClientState = env.MICROSOFT_WEBHOOK_CLIENT_STATE;

  if (!expectedClientState) {
    logger.error("MICROSOFT_WEBHOOK_CLIENT_STATE not configured");
    return NextResponse.json(
      { error: "Webhook not configured" },
      { status: 500 },
    );
  }

  for (const notification of body.value) {
    if (notification.clientState !== expectedClientState) {
      logger.warn("Invalid or missing clientState", {
        subscriptionId: notification.subscriptionId,
      });
      return NextResponse.json(
        { error: "Unauthorized webhook request" },
        { status: 403 },
      );
    }
  }

  logger.info("Received webhook notification - acknowledging immediately", {
    notificationCount: body.value.length,
    subscriptionIds: body.value.map((n) => n.subscriptionId),
  });

  // Persist only event identity; neither client state nor mail content belongs in the queue.
  const notifications = body.value.map((item): OutlookWebhookNotification => {
    if (item.lifecycleEvent)
      return {
        subscriptionId: item.subscriptionId,
        lifecycleEvent: item.lifecycleEvent,
      };
    return {
      subscriptionId: item.subscriptionId,
      changeType: item.changeType,
      resourceData: { id: item.resourceData.id },
    };
  });
  if (getQueueBackend() === "bullmq") {
    // Independent jobs prevent one throttled mailbox from blocking the rest of a batch.
    await Promise.all(
      notifications.map((notification) =>
        enqueueBullmqHttpJob({
          queueName: "outlook-webhooks",
          path: "/api/outlook/webhook/process",
          body: { value: [notification] },
          jobOptions: {
            attempts: 12,
            backoff: { type: "exponential", delay: 30_000 },
          },
        }),
      ),
    );
    return NextResponse.json({ accepted: true }, { status: 202 });
  }
  const notifiedAccounts = new Set<string>();

  // Process notifications asynchronously using after() to avoid Microsoft webhook timeout
  // Microsoft expects a response within 3 seconds
  after(() =>
    runWithBackgroundLoggerFlush({
      logger,
      task: () =>
        processNotificationsAsync(notifications, logger, notifiedAccounts),
      extra: { url: "/api/outlook/webhook" },
    }),
  );

  return NextResponse.json({ ok: true });
});
