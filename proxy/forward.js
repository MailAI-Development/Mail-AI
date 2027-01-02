/**
 * Forwarding addresses: each account gets <code>@in.mailai.uk (FORWARD_DOMAIN). Cloudflare Email Routing hands
 * mail for that domain to this Worker's email() handler, which reads it like the app does: a cheap relevance check
 * (the app's own, web/src/relevance.ts), the plan's daily limit, then the same extraction as /v2/extract.
 *
 * The server normally keeps nothing from emails, but forwarded ones can arrive while the app is closed, so what
 * was found waits in D1 `forwarded` until the app collects it: the vessels and cargoes with the sender, subject and
 * date, never the email text. Collected rows are deleted (POST /v2/forwarded/ack), anything else after 14 days.
 *
 *   GET  /v2/forward          -> {address}   this account's address (made on first ask); 404 while FORWARD_DOMAIN is unset
 *   POST /v2/forward/reset    -> {address}   a new address; the old one stops working
 *   GET  /v2/forwarded        -> {items: [{id, received, from, subject, vessels, cargoes, notice}]}
 *   POST /v2/forwarded/ack    body {ids: [...]} -> {deleted}
 */
import PostalMime from "postal-mime";
import { looksRelevant } from "../web/src/relevance.ts";
import { trimBody } from "./extract.js";
import { consume, refund } from "./account.js";

const KEEP_DAYS = 14;
const MAX_RAW_BYTES = 10 * 1024 * 1024;
// No 0/o, 1/l/i: easy to read out or type. 10 characters ≈ 49 bits, so addresses can't be guessed.
const ALPHABET = "abcdefghjkmnpqrstuvwxyz23456789";

function newCode() {
  const bytes = crypto.getRandomValues(new Uint8Array(10));
  return [...bytes].map((b) => ALPHABET[b % ALPHABET.length]).join("");
}

const json = (status, body) => new Response(JSON.stringify(body), { status, headers: { "Content-Type": "application/json" } });

async function addressFor(env, userId, fresh = false) {
  if (!fresh) {
    const row = await env.DB.prepare("SELECT code FROM forward_addresses WHERE user_id = ?1").bind(userId).first();
    if (row) return `${row.code}@${env.FORWARD_DOMAIN}`;
  }
  const code = newCode();
  await env.DB.prepare(
    "INSERT INTO forward_addresses (code, user_id, created) VALUES (?1, ?2, ?3) ON CONFLICT (user_id) DO UPDATE SET code = ?1, created = ?3",
  ).bind(code, userId, new Date().toISOString()).run();
  return `${code}@${env.FORWARD_DOMAIN}`;
}

/** The /v2/forward* and /v2/forwarded* API for a signed-in account row. */
export async function handleForwardApi(request, env, account, pathname) {
  if (pathname === "/v2/forward" || pathname === "/v2/forward/reset") {
    if (!env.FORWARD_DOMAIN) return json(404, { detail: "Forwarding isn't switched on" });
    if (pathname === "/v2/forward" && request.method === "GET") return json(200, { address: await addressFor(env, account.user_id) });
    if (pathname === "/v2/forward/reset" && request.method === "POST") return json(200, { address: await addressFor(env, account.user_id, true) });
  }
  if (pathname === "/v2/forwarded" && request.method === "GET") {
    const { results } = await env.DB.prepare(
      "SELECT id, received, sender, subject, vessels, cargoes, notice FROM forwarded WHERE user_id = ?1 ORDER BY id LIMIT 200",
    ).bind(account.user_id).all();
    return json(200, {
      items: results.map((r) => ({
        id: r.id, received: r.received, from: r.sender || "", subject: r.subject || "", notice: r.notice || null,
        vessels: r.vessels ? JSON.parse(r.vessels) : [], cargoes: r.cargoes ? JSON.parse(r.cargoes) : [],
      })),
    });
  }
  if (pathname === "/v2/forwarded/ack" && request.method === "POST") {
    let ids = [];
    try {
      ids = ((await request.json())?.ids || []).map(Number).filter(Number.isInteger).slice(0, 200);
    } catch {}
    if (!ids.length) return json(200, { deleted: 0 });
    const marks = ids.map((_, i) => `?${i + 2}`).join(",");
    const r = await env.DB.prepare(`DELETE FROM forwarded WHERE user_id = ?1 AND id IN (${marks})`).bind(account.user_id, ...ids).run();
    return json(200, { deleted: r.meta?.changes ?? 0 });
  }
  return json(405, { detail: "Method not allowed" });
}

/** HTML body to text for extraction: rows and paragraphs on their own lines, table cells apart (lists are often tables). */
export function htmlToText(html) {
  const named = { nbsp: " ", amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
  return html
    .replace(/<(script|style|head|title)\b[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6]|table|blockquote)>/gi, "\n")
    .replace(/<\/t[dh]>/gi, "\t")
    .replace(/<[^>]+>/g, "")
    .replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e) =>
      e[0] === "#" ? String.fromCodePoint(e[1].toLowerCase() === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : named[e.toLowerCase()] ?? m)
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/** "FW: RE: Fwd: open tonnage" -> "open tonnage" */
export const stripForward = (s) => s.replace(/^\s*((fw|fwd|re|aw|tr|wg)\s*:\s*)+/i, "").trim();

/** Who really sent it: the first "From:" line of a forwarded message's header block, else the envelope sender. */
export function originalSender(body, fallback) {
  const m = /^\s*\*?From:\*?\s*(.+)$/im.exec(body.split(/\r?\n/, 60).join("\n"));
  if (!m) return fallback;
  const v = m[1].trim();
  return (/^"?([^"<]+?)"?\s*</.exec(v)?.[1] || v.replace(/[<>]/g, "")).trim().slice(0, 200);
}

async function save(env, userId, row) {
  await env.DB.batch([
    env.DB.prepare("DELETE FROM forwarded WHERE received < ?1").bind(new Date(Date.now() - KEEP_DAYS * 864e5).toISOString()),
    env.DB.prepare("INSERT INTO forwarded (user_id, received, sender, subject, vessels, cargoes, notice) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7)")
      .bind(userId, new Date().toISOString(), row.sender || null, row.subject || null,
        row.vessels ? JSON.stringify(row.vessels) : null, row.cargoes ? JSON.stringify(row.cargoes) : null, row.notice || null),
  ]);
}

/**
 * Cloudflare Email Routing -> here. `extract(env, text)` is worker.js's runExtraction. Never logs email content.
 * Rejected mail bounces to whoever forwarded it, which is how they hear about a wrong address or a used-up limit.
 */
export async function receiveEmail(message, env, extract) {
  const [local, host] = String(message.to || "").toLowerCase().split("@");
  if (!env.FORWARD_DOMAIN || host !== env.FORWARD_DOMAIN.toLowerCase()) return message.setReject("Unknown address");
  const account = await env.DB.prepare(
    "SELECT u.* FROM forward_addresses f JOIN users u ON u.user_id = f.user_id WHERE f.code = ?1",
  ).bind(local.split("+")[0]).first();
  if (!account) return message.setReject("Unknown Mail AI address");
  if (message.rawSize > MAX_RAW_BYTES) return message.setReject("Email too large for Mail AI");

  const mail = await PostalMime.parse(message.raw);
  const subject = stripForward(mail.subject || "");
  const body = mail.text?.trim() ? mail.text : mail.html ? htmlToText(mail.html) : "";
  const envelope = (mail.from?.address || message.from || "").toLowerCase();

  // Gmail makes you confirm a forwarding address with a code it emails there: show that email in the app.
  if (envelope.endsWith("@google.com") && /forwarding/i.test(envelope + subject)) {
    await save(env, account.user_id, { sender: "Gmail", subject, notice: body.slice(0, 1500) });
    return;
  }
  if (!body.trim() || !looksRelevant(subject, body)) return; // not a list or an order: dropped, not counted

  const gate = await consume(env, account);
  if (!gate.ok) return message.setReject(gate.reason === "expired" ? "Your Mail AI trial or plan has ended" : "Today's Mail AI email limit is used up");

  const text = `Subject: ${subject}\n\n${trimBody(body)}`.slice(0, parseInt(env.MAX_INPUT_CHARS || "40000", 10));
  let found = null;
  for (let attempt = 0; attempt < 2 && !found; attempt++) {
    try {
      found = await extract(env, text);
    } catch (e) {
      console.log(`forwarded extract failed: ${e}`);
    }
  }
  if (!found) {
    await refund(env, account);
    await save(env, account.user_id, { sender: originalSender(body, mail.from?.name || envelope), subject, notice: "Mail AI couldn't read this email. Please forward it again." });
    return;
  }
  await save(env, account.user_id, { sender: originalSender(body, mail.from?.name || envelope), subject, vessels: found.vessels, cargoes: found.cargoes });
}
