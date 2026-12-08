import { enqueueBullmqHttpJob } from "@/utils/queue/bullmq";

export async function enqueueOutlookReconciliation(emailAccountId: string) {
  await enqueueBullmqHttpJob({
    queueName: "outlook-reconcile",
    path: "/api/outlook/reconcile",
    body: { emailAccountId },
    jobOptions: {
      attempts: 12,
      backoff: { type: "exponential", delay: 30_000 },
    },
  });
}
