import { readFileSync } from "node:fs";
import { load } from "cheerio";
import { z } from "zod";
import type { OutlookClient } from "./client";

const signature = z
  .object({
    html: z.string().min(1),
    cid: z.string().regex(/^[\w.-]+$/),
    png: z.string().min(12).max(500_000),
  })
  .refine(
    (s) => s.html.includes(`cid:${s.cid}`) && s.png.startsWith("iVBORw0KGgo"),
  );
const schema = z.object({
  respondCategory: z.string().min(1).optional(),
  accountId: z.string().min(1),
  objectId: z.string().min(1),
  address: z.string().email(),
  avoid: z.array(z.string().min(1)).optional(),
  instructions: z.string().min(1),
  style: z.string().min(1),
  new: signature,
  reply: signature,
});
export type DraftProfile = z.infer<typeof schema>;
export function selectProfile(value: unknown, id: string) {
  const profiles = z
    .array(schema)
    .min(1)
    .parse(Array.isArray(value) ? value : [value]);
  for (const field of ["accountId", "objectId", "address"] as const) {
    const keys = profiles.map((p) => p[field].trim().toLowerCase());
    if (new Set(keys).size !== profiles.length)
      throw new Error("Ambiguous Outlook profile");
  }
  return profiles.find((p) => p.accountId === id) ?? null;
}
export function draftProfile(id?: string) {
  const file = process.env.OUTLOOK_DRAFT_PROFILE_FILE;
  if (!file || !id) return null;
  return selectProfile(JSON.parse(readFileSync(file, "utf8")), id);
}
export async function verifyProfile(client: OutlookClient, p: DraftProfile) {
  const me = await client.getUserProfile();
  if (
    me.id !== p.objectId ||
    (me.mail || me.userPrincipalName)?.toLowerCase() !== p.address.toLowerCase()
  )
    throw new Error("Draft account mismatch");
}
const quoteSelector =
  '#divRplyFwdMsg,blockquote,.gmail_quote,[data-email-preserved-kind="quote"]';
export function activeLogo(html: string, p: DraftProfile) {
  const $ = load(html);
  const quote = $(quoteSelector).first();
  quote.nextAll().remove();
  quote.remove();
  const refs = $("img")
    .toArray()
    .map((n) => $(n).attr("src"))
    .filter(
      (src) => src === `cid:${p.new.cid}` || src === `cid:${p.reply.cid}`,
    );
  if (refs.length !== 1)
    throw new Error("Review existing signature before editing");
  return refs[0]?.slice(4);
}
export function formatDraft(
  html: string,
  p: DraftProfile,
  kind: "new" | "reply",
) {
  const $ = load(html);
  const quote = $(quoteSelector).first();
  if (quote.is("#divRplyFwdMsg") && quote.prev().is("hr"))
    quote.prev().remove();
  const history = quote.length
    ? [
        quote,
        ...quote
          .nextAll()
          .toArray()
          .map((n) => $(n)),
      ]
        .map((n) => {
          const out = $.html(n);
          n.remove();
          return out;
        })
        .join("")
    : "";
  const signatureBlocks = $(
    '[id="Signature"],[data-email-preserved-kind="signature"]',
  );
  if (signatureBlocks.length > 1) throw new Error("Ambiguous draft signatures");
  signatureBlocks.remove();
  const last = $("p,div").last();
  const signatureText = load(p[kind].html)("#Signature > p, #Signature > div")
    .first()
    .text()
    .trim()
    .toLowerCase();
  if (
    signatureText &&
    last.length &&
    !last.find("img,a").length &&
    last.text().trim().toLowerCase() === signatureText
  )
    last.remove();
  const previous = $("[data-managed-body]");
  if (previous.length === 1) previous.replaceWith(previous.html() ?? "");
  if (
    $("img")
      .toArray()
      .some((n) =>
        [p.new.cid, p.reply.cid].includes(
          ($(n).attr("src") ?? "").replace(/^cid:/, ""),
        ),
      )
  )
    throw new Error("Unrecognised signature layout");
  $("*").each((_, node) => {
    const el = $(node);
    const style = el
      .attr("style")
      ?.split(";")
      .filter((v) => !/^\s*(font(-family|-size)?|color)\s*:/i.test(v))
      .join(";");
    if (style) el.attr("style", style);
    else el.removeAttr("style");
    if (el.is("font"))
      el.removeAttr("face").removeAttr("size").removeAttr("color");
  });
  const authored = $("body").text().toLowerCase();
  if (p.avoid?.some((term) => authored.includes(term.toLowerCase())))
    throw new Error("Review draft wording");
  const body = ($("body").html() ?? "").replace(/(<br\s*\/?>\s*)+$/i, "");
  return (
    '<div data-managed-body="true" style="' +
    p.style +
    '">' +
    body +
    "</div><br>" +
    p[kind].html +
    (history ? `<br>${history}` : "")
  );
}
