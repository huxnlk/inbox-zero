// Explicit, read-only review. Never refresh authorization or change mail here.
import "dotenv/config";
import prisma from "@/utils/prisma";
import { collect } from "@/utils/outlook/collect-review";
export { collect };
if (process.argv[1]?.replaceAll("\\", "/").endsWith("/review-outlook.ts"))
  collect(process.argv.slice(2))
    .then((result) => console.log(JSON.stringify(result)))
    .catch(() => {
      console.error(
        "Mailbox review incomplete. Verify account, provider, paging and database availability.",
      );
      process.exitCode = 1;
    })
    .finally(() => prisma.$disconnect());
