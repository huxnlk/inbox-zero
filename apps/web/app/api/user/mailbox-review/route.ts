import { NextResponse } from "next/server";
import { withEmailAccount } from "@/utils/middleware";
import { draftProfile } from "@/utils/outlook/draft-profile";
import prisma from "@/utils/prisma";
import { collect } from "@/utils/outlook/collect-review";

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
      const result = await collect(
        [
          owner.email,
          owner.account.providerAccountId,
          draftProfile(id)?.respondCategory ?? "Follow up",
        ],
        { id, userId },
      );
      return NextResponse.json(result, { headers });
    } catch {
      return new NextResponse(null, { status: 503, headers });
    }
  },
  { requestTiming: {} },
);
