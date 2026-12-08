import { NextResponse } from "next/server";
import { withError } from "@/utils/middleware";
import { isAuthorizedCronOrInternalRequest } from "@/utils/cron";
import prisma from "@/utils/prisma";
import { enqueueOutlookReconciliation } from "@/utils/outlook/reconciliation-queue";
export const maxDuration = 300;
export const POST = withError("cron/outlook-reconcile", async (request) => {
  if (!isAuthorizedCronOrInternalRequest(request))
    return NextResponse.json({ error: "Unauthorized" }, { status: 401 });
  const accounts = await prisma.emailAccount.findMany({
    where: {
      account: { provider: "microsoft", disconnectedAt: null },
      rules: { some: { enabled: true } },
    },
    select: { id: true },
  });
  await Promise.all(
    accounts.map((account) => enqueueOutlookReconciliation(account.id)),
  );
  return NextResponse.json({ queuedAccounts: accounts.length });
});
