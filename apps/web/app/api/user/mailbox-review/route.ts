import { NextResponse } from "next/server";
import { withEmailAccount } from "@/utils/middleware";
import { draftProfile } from "@/utils/outlook/draft-profile";
import prisma from "@/utils/prisma";
import { collect } from "@/utils/outlook/collect-review";
import { redis } from "@/utils/redis";
import {
  outlookReconciliationKey,
  type OutlookReconciliationCheckpoint,
} from "@/utils/outlook/reconcile";

export const GET = withEmailAccount(
  "user/mailbox-review",
  async (request) => {
    const { emailAccountId: id, userId } = request.auth;
    const headers = { "Cache-Control": "private, no-store" };
    if (new URL(request.url).searchParams.get("scope") !== id)
      return new NextResponse(null, { status: 403, headers });
    try {
      const owner = await prisma.emailAccount.findUniqueOrThrow({
        where: { id, userId },
        select: {
          email: true,
          account: { select: { providerAccountId: true, provider: true } },
        },
      });
      if (owner.account.provider !== "microsoft")
        return new NextResponse(null, { status: 400, headers });
      const profile = draftProfile(id);
      const result = await collect(
        [
          owner.email,
          owner.account.providerAccountId,
          profile?.respondCategory ?? "Follow up",
        ],
        { id, userId },
      );
      const sync = await Promise.all(
        (["INBOX", "SENT"] as const).map(async (folder) => {
          const checkpoint = await redis
            .get<OutlookReconciliationCheckpoint>(
              outlookReconciliationKey(id, folder),
            )
            .catch(() => null);
          const progress = Date.parse(checkpoint?.lastProgressAt ?? "");
          const age = Date.now() - progress;
          return {
            folder,
            attention:
              !checkpoint?.initialized ||
              checkpoint.pending ||
              !Number.isFinite(age) ||
              age < -60_000 ||
              age > 900_000,
          };
        }),
      );
      return NextResponse.json(
        {
          ...result,
          sync,
          profileReady:
            !!profile &&
            profile.objectId === owner.account.providerAccountId &&
            profile.address.toLowerCase() === owner.email.toLowerCase(),
        },
        { headers },
      );
    } catch {
      return new NextResponse(null, { status: 503, headers });
    }
  },
  { requestTiming: {} },
);
