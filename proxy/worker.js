/**
 * Mail AI API (Cloudflare Worker), reached at https://mailai.uk/v2/*. The same Worker serves the website and the web app
 * (website/, static assets: see wrangler.toml); only the API paths run this code. Holds the OpenAI key server-side.
 *
 *   POST /v2/extract   Authorization: Bearer <Microsoft ID token>  (web app)  or X-App-Token (eval scripts)
 *                      body {"subject", "body"} -> {"vessels": [...], "cargoes": [...]}; prompt, schema and cleanup in extract.js
 *   POST /v2/try       homepage "Try it" box, no sign-in: body {"text"} (one email) -> same output as /v2/extract;
 *                      limited to TRY_PER_VISITOR a day per visitor (hashed IP) and TRY_PER_DAY in total (D1 try_usage)
 *   GET  /v2/guest     drag-in mode (mailai.uk/app without signing in): -> {"left", "limit"} free emails today
 *   POST /v2/guest     body {"subject", "body"} -> /v2/extract's output plus "left"; GUEST_PER_VISITOR a day per
 *                      visitor (hashed IP) and GUEST_PER_DAY in total (D1 try_usage, keys prefixed "g:")
 *   POST /v2/event     body {"e": name}: adds one to that step's count for today (D1 events), anonymous; -> 204
 *   /v2/forward, /v2/forward/reset, /v2/forwarded, /v2/forwarded/ack   forwarding address and what it received (forward.js)
 *   email()            forwarded emails from Cloudflare Email Routing (forward.js)
 *   GET  /v2/me        plan, trial and usage for the signed-in user (account.js)
 *   POST /v2/checkout, /v2/checkout/confirm, /v2/billing-portal, /stripe/webhook   Stripe billing (stripe.js)
 *   POST /kofi/webhook legacy: records Ko-fi payments (kofi.js)
 *   /v1/extract, /v2/license   retired 2026-11-27 (desktop app, licence keys): 410 Gone
 *
 * Secrets: OPENAI_API_KEY; MAILAI_APP_SECRET (X-App-Token for eval scripts); KOFI_VERIFICATION_TOKEN;
 *          STRIPE_SECRET_KEY, STRIPE_WEBHOOK_SECRET, STRIPE_PORTAL_CONFIG, STRIPE_CHECKOUT_ALLOW.
 * Vars (wrangler.toml): OPENAI_MODEL_V2 (default gpt-5.4-mini), OPENAI_REASONING_V2 (optional reasoning effort,
 * e.g. "low"; the model's default when unset), MAX_INPUT_CHARS, MS_CLIENT_ID.
 * D1 binding DB (migrations/): users (incl. Stripe plan), subscriptions (Ko-fi), usage, grants, try_usage, events, forward_addresses, forwarded.
 */

import { SYSTEM_PROMPT, RESPONSE_FORMAT, trimBody, cleanVessels, cleanCargoes } from "./extract.js";
import { verifyMicrosoftToken } from "./auth.js";
import { getOrCreateUser, getStatus, consume, refund } from "./account.js";
import { handleKofiPayment } from "./kofi.js";
import { handleForwardApi, receiveEmail } from "./forward.js";
import { checkoutAllowed, createCheckout, confirmCheckout, createPortal, verifyWebhook, subscriptionIdFromEvent, syncSubscription } from "./stripe.js";

// Where Stripe sends people back to. The client says which; only these are accepted.
const APP_URLS = ["https://mailai.uk/app/", "http://localhost:5173/"];

const OPENAI_URL = "https://api.openai.com/v1/chat/completions";
// Netlify gives up on a forwarded request after ~30s; fail cleanly before that.
const UPSTREAM_TIMEOUT_MS = 25000;

function json(status, body) {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json" },
  });
}

// Constant-time comparison: hash both sides to equal-length digests, then XOR-compare.
async function safeEqual(a, b) {
  const enc = new TextEncoder();
  const [da, db] = await Promise.all([
    crypto.subtle.digest("SHA-256", enc.encode(a)),
    crypto.subtle.digest("SHA-256", enc.encode(b)),
  ]);
  const x = new Uint8Array(da), y = new Uint8Array(db);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x[i] ^ y[i];
  return diff === 0;
}

async function authorized(request, env) {
  const token = request.headers.get("X-App-Token") || "";
  return Boolean(env.MAILAI_APP_SECRET) && (await safeEqual(token, env.MAILAI_APP_SECRET));
}

async function webUser(request, env) {
  const bearer = (request.headers.get("Authorization") || "").match(/^Bearer\s+(.+)$/i)?.[1];
  return bearer ? verifyMicrosoftToken(bearer, env.MS_CLIENT_ID) : null;
}

async function handleMe(request, env) {
  const user = await webUser(request, env);
  if (!user) return json(401, { detail: "Unauthorized" });
  return json(200, await getStatus(env, await getOrCreateUser(env, user)));
}

// Ko-fi posts application/x-www-form-urlencoded with one field, `data`, holding the JSON payload.
async function handleKofi(request, env) {
  let d;
  try {
    d = JSON.parse((await request.formData()).get("data"));
  } catch {
    return json(400, { detail: "Invalid payload" });
  }
  if (!env.KOFI_VERIFICATION_TOKEN || !(await safeEqual(String(d?.verification_token || ""), env.KOFI_VERIFICATION_TOKEN))) {
    return json(401, { detail: "Unauthorized" });
  }
  // Ko-fi retries on non-200, so always 200 once the token checks out (failures are logged).
  return json(200, { ok: true, result: await handleKofiPayment(env, d) });
}

async function readJson(request) {
  try {
    return await request.json();
  } catch {
    return null;
  }
}

async function handleCheckout(request, env) {
  const user = await webUser(request, env);
  if (!user) return json(401, { detail: "Unauthorized" });
  const body = await readJson(request);
  const row = await getOrCreateUser(env, user);
  if (!checkoutAllowed(env, row.email)) return json(403, { detail: "Checkout isn't open yet." });
  const appUrl = APP_URLS.includes(body?.app_url) ? body.app_url : APP_URLS[0];
  try {
    return json(200, { clientSecret: await createCheckout(env, row, body?.plan, body?.interval, appUrl) });
  } catch (e) {
    console.log(`checkout failed: ${e}`);
    return json(400, { detail: "Couldn't start checkout." });
  }
}

async function handleCheckoutConfirm(request, env) {
  const user = await webUser(request, env);
  if (!user) return json(401, { detail: "Unauthorized" });
  const body = await readJson(request);
  const row = await getOrCreateUser(env, user);
  try {
    await confirmCheckout(env, row, String(body?.session_id || ""));
  } catch (e) {
    console.log(`checkout confirm failed: ${e}`);
    return json(400, { detail: "Couldn't confirm that payment." });
  }
  return json(200, await getStatus(env, await getOrCreateUser(env, user)));
}

async function handlePortal(request, env) {
  const user = await webUser(request, env);
  if (!user) return json(401, { detail: "Unauthorized" });
  const body = await readJson(request);
  const row = await getOrCreateUser(env, user);
  try {
    return json(200, { url: await createPortal(env, row, APP_URLS.includes(body?.app_url) ? body.app_url : APP_URLS[0]) });
  } catch (e) {
    console.log(`portal failed: ${e}`);
    return json(400, { detail: "Couldn't open subscription settings." });
  }
}

// Stripe webhooks: verify the signature over the raw body, then re-read the subscription from Stripe.
async function handleStripeWebhook(request, env) {
  const raw = await request.text();
  if (!(await verifyWebhook(raw, request.headers.get("Stripe-Signature"), env.STRIPE_WEBHOOK_SECRET))) {
    return json(400, { detail: "Bad signature" });
  }
  const event = JSON.parse(raw);
  const subId = subscriptionIdFromEvent(event);
  if (subId) {
    try {
      await syncSubscription(env, subId, event.data?.object?.client_reference_id);
    } catch (e) {
      console.log(`stripe webhook ${event.type} sync failed: ${e}`);
      return json(500, { detail: "Sync failed" }); // Stripe retries
    }
  }
  return json(200, { received: true });
}

// One OpenAI call with the extraction prompt; throws on any failure. Never logs email content.
async function runExtraction(env, text) {
  const resp = await fetch(OPENAI_URL, {
    method: "POST",
    headers: {
      "Authorization": `Bearer ${env.OPENAI_API_KEY}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      model: env.OPENAI_MODEL_V2 || "gpt-5.4-mini",
      messages: [
        { role: "system", content: SYSTEM_PROMPT },
        { role: "user", content: text },
      ],
      response_format: RESPONSE_FORMAT,
      ...(env.OPENAI_REASONING_V2 ? { reasoning_effort: env.OPENAI_REASONING_V2 } : {}),
    }),
    signal: AbortSignal.timeout(UPSTREAM_TIMEOUT_MS),
  });
  if (!resp.ok) {
    throw new Error(`OpenAI error ${resp.status}: ${(await resp.text()).slice(0, 500)}`);
  }
  const data = await resp.json();
  const parsed = JSON.parse(data.choices[0].message.content);
  return { vessels: cleanVessels(parsed.vessels), cargoes: cleanCargoes(parsed.cargoes) };
}

// Anonymous usage counts (D1 events): one number per step per day, nothing about who. The site and app send these
// with navigator.sendBeacon (website/count.js, web/src/count.ts); ?nocount in the address stops a browser counting.
const EVENTS = new Set([
  "home_visit",      // homepage opened (once per browser tab session)
  "home_video",      // demo video started
  "home_sample",     // "Or load a sample" in the homepage try box
  "home_trial",      // a "Start free trial" / "Try a sample" link on the homepage clicked
  "app_signed_out",  // app opened while signed out
  "app_guest",       // app opened without signing in (drag-in / try mode)
  "app_sample",      // sample list shown in the app
  "signin_click",    // "Sign in with Microsoft" clicked
  "app_signed_in",   // app opened signed in
  "plans_open",      // plans shown in the app
  "checkout_start",  // a plan chosen, Stripe checkout opened
]);
const BOT_UA = /bot|crawl|spider|slurp|preview|headless|lighthouse|facebookexternalhit/i;
async function handleEvent(request, env) {
  let name = "";
  try {
    name = String((await request.json())?.e || "");
  } catch {}
  if (!EVENTS.has(name) || BOT_UA.test(request.headers.get("user-agent") || "")) return new Response(null, { status: 204 });
  const day = new Date().toISOString().slice(0, 10);
  await env.DB.prepare(
    "INSERT INTO events (day, name, count) VALUES (?1, ?2, 1) ON CONFLICT (day, name) DO UPDATE SET count = count + 1",
  ).bind(day, name).run();
  return new Response(null, { status: 204 });
}

// "Try it" box on the homepage: no sign-in, so it's limited per visitor per day and in total per day.
// Visitors are counted by a hash of IP + day + server secret; the IP itself is never stored.
const TRY_MAX_CHARS = 8000;
async function tryKey(request, env, day) {
  // Served by Cloudflare directly, cf-connecting-ip is the visitor. Proxied by Netlify (TRUST_NETLIFY_IP = "1", only until
  // mailai.uk's DNS moves), the visitor is in x-nf-client-connection-ip instead; anyone could send that header, so it's
  // ignored otherwise.
  const viaNetlify = env.TRUST_NETLIFY_IP === "1" && request.headers.get("x-nf-client-connection-ip");
  const ip = viaNetlify || request.headers.get("cf-connecting-ip") || "unknown";
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`${ip}|${day}|${env.MAILAI_APP_SECRET || ""}`));
  return [...new Uint8Array(digest)].slice(0, 16).map((b) => b.toString(16).padStart(2, "0")).join("");
}
async function bumpTry(env, key, day, by) {
  const row = await env.DB.prepare(
    "INSERT INTO try_usage (key, day, count) VALUES (?1, ?2, ?3) ON CONFLICT (key, day) DO UPDATE SET count = count + ?3 RETURNING count",
  ).bind(key, day, by).first();
  return row?.count ?? 0;
}

async function handleTry(request, env) {
  let body;
  try {
    body = await request.json();
  } catch {
    return json(400, { detail: "Invalid JSON" });
  }
  const raw = typeof body?.text === "string" ? body.text.trim() : "";
  if (!raw) return json(400, { detail: "Paste an email first." });
  if (raw.length > TRY_MAX_CHARS) return json(400, { detail: `That's too long for the try-it box (max ${TRY_MAX_CHARS.toLocaleString("en-GB")} characters). Paste one email.` });

  // Limits, checked before spending on OpenAI.
  const day = new Date().toISOString().slice(0, 10);
  const perVisitor = parseInt(env.TRY_PER_VISITOR || "5", 10);
  const perDay = parseInt(env.TRY_PER_DAY || "300", 10);
  const key = await tryKey(request, env, day);
  if ((await bumpTry(env, "*", day, 1)) > perDay) {
    await bumpTry(env, "*", day, -1);
    return json(429, { detail: "The try-it box is busy today. Start a free trial to use Mail AI on your own inbox." });
  }
  if ((await bumpTry(env, key, day, 1)) > perVisitor) {
    await bumpTry(env, key, day, -1);
    await bumpTry(env, "*", day, -1);
    return json(429, { detail: `That's the ${perVisitor} free tries for today. Start a free trial to use Mail AI on your own inbox.` });
  }

  const first = raw.split("\n", 1)[0];
  const subject = /^subject:/i.test(first) ? first.replace(/^subject:\s*/i, "") : "";
  const rest = subject ? raw.slice(first.length) : raw;
  try {
    return json(200, await runExtraction(env, `Subject: ${subject}\n\n${trimBody(rest)}`));
  } catch (e) {
    console.log(`try extract failed: ${e}`);
    await bumpTry(env, key, day, -1);
    await bumpTry(env, "*", day, -1);
    return json(502, { detail: "Something went wrong. Please try again." });
  }
}

// Drag-in mode: the web app without signing in. Emails are dropped or pasted in; limited like the try box,
// but with a larger daily allowance per visitor. Same hashed-IP key, prefixed so the two allowances are separate.
function guestLimits(env) {
  return { perVisitor: parseInt(env.GUEST_PER_VISITOR || "20", 10), perDay: parseInt(env.GUEST_PER_DAY || "2000", 10) };
}

async function guestUsed(env, key, day) {
  const row = await env.DB.prepare("SELECT count FROM try_usage WHERE key = ?1 AND day = ?2").bind(key, day).first();
  return row?.count ?? 0;
}

async function handleGuest(request, env) {
  const day = new Date().toISOString().slice(0, 10);
  const { perVisitor, perDay } = guestLimits(env);
  const key = `g:${await tryKey(request, env, day)}`;
  if (request.method === "GET") {
    return json(200, { left: Math.max(0, perVisitor - (await guestUsed(env, key, day))), limit: perVisitor });
  }

  let body;
  try {
    body = await request.json();
  } catch {
    return json(400, { detail: "Invalid JSON" });
  }
  const subject = typeof body?.subject === "string" ? body.subject : "";
  if (typeof body?.body !== "string" || !body.body.trim()) return json(400, { detail: "Invalid request" });
  const text = `Subject: ${subject}

${trimBody(body.body)}`;
  if (text.length > parseInt(env.MAX_INPUT_CHARS || "40000", 10)) return json(400, { detail: "Input too large" });

  // Limits, checked before spending on OpenAI.
  if ((await bumpTry(env, "g*", day, 1)) > perDay) {
    await bumpTry(env, "g*", day, -1);
    return json(429, { detail: "busy", left: 0, limit: perVisitor });
  }
  const used = await bumpTry(env, key, day, 1);
  if (used > perVisitor) {
    await bumpTry(env, key, day, -1);
    await bumpTry(env, "g*", day, -1);
    return json(429, { detail: "daily_cap", left: 0, limit: perVisitor });
  }

  try {
    return json(200, { ...(await runExtraction(env, text)), left: perVisitor - used, limit: perVisitor });
  } catch (e) {
    console.log(`guest extract failed: ${e}`);
    await bumpTry(env, key, day, -1);
    await bumpTry(env, "g*", day, -1);
    return json(502, { detail: "Upstream error" });
  }
}

async function handleExtractV2(request, env) {
  const user = await webUser(request, env);
  if (!user && !(await authorized(request, env))) {
    return json(401, { detail: "Unauthorized" });
  }
  // Web-app users: plan + daily cap, checked BEFORE spending on OpenAI. (App token = eval scripts: no limits.)
  let account = null;
  if (user) {
    account = await getOrCreateUser(env, user);
    const gate = await consume(env, account);
    if (!gate.ok) {
      return json(gate.reason === "expired" ? 402 : 429, { detail: gate.reason, status: gate.status });
    }
  }
  let body;
  try {
    body = await request.json();
  } catch {
    return json(400, { detail: "Invalid JSON" });
  }
  const subject = typeof body?.subject === "string" ? body.subject : "";
  if (typeof body?.body !== "string" || !body.body.trim()) {
    return json(400, { detail: "Invalid request" });
  }
  const text = `Subject: ${subject}

${trimBody(body.body)}`;
  if (text.length > parseInt(env.MAX_INPUT_CHARS || "40000", 10)) {
    return json(400, { detail: "Input too large" });
  }

  try {
    return json(200, await runExtraction(env, text));
  } catch (e) {
    // Never log email content; only the error.
    console.log(`v2 extract failed: ${e}`);
    if (account) await refund(env, account);
    return json(502, { detail: "Upstream error" });
  }
}

// Static files under /media (the demo video) with byte ranges: Safari won't play a video without them, and the
// static asset server always sends the whole file.
async function serveMedia(request, env) {
  const range = /^bytes=(\d*)-(\d*)$/.exec(request.headers.get("Range") || "");
  const plain = new Request(request.url, { method: request.method === "HEAD" ? "HEAD" : "GET" });
  const res = await env.ASSETS.fetch(plain);
  const headers = new Headers(res.headers);
  headers.set("Accept-Ranges", "bytes");
  if (!range || !res.ok || request.method === "HEAD") return new Response(res.body, { status: res.status, headers });
  const buf = await res.arrayBuffer();
  const size = buf.byteLength;
  let start = range[1] === "" ? size - Number(range[2]) : Number(range[1]);
  let end = range[1] === "" || range[2] === "" ? size - 1 : Math.min(Number(range[2]), size - 1);
  if (!(start >= 0) || start > end || start >= size) {
    headers.set("Content-Range", `bytes */${size}`);
    return new Response(null, { status: 416, headers });
  }
  headers.set("Content-Range", `bytes ${start}-${end}/${size}`);
  headers.set("Content-Length", String(end - start + 1));
  headers.delete("ETag"); // a part, not the whole file
  return new Response(buf.slice(start, end + 1), { status: 206, headers });
}

export default {
  // Forwarded emails (Cloudflare Email Routing for FORWARD_DOMAIN): forward.js.
  async email(message, env) {
    await receiveEmail(message, env, runExtraction);
  },

  async fetch(request, env) {
    const url = new URL(request.url);
    const { pathname } = url;

    // www.mailai.uk -> mailai.uk (Microsoft sign-in only knows mailai.uk).
    if (url.hostname === "www.mailai.uk") return Response.redirect(`https://mailai.uk${pathname}${url.search}`, 301);
    if (pathname.startsWith("/media/") && env.ASSETS) return serveMedia(request, env);

    if (request.method === "GET" && (pathname === "/health" || pathname === "/v1/health")) {
      return json(200, { ok: true });
    }
    // Retired 2026-11-27: the desktop app (v1) and licence-key redemption.
    if (pathname === "/v1/extract" || pathname === "/v2/license") return json(410, { detail: "The Mail AI desktop app and licence keys have been retired. Use Mail AI at https://mailai.uk/app" });
    if (pathname === "/v2/extract") {
      if (request.method !== "POST") return json(405, { detail: "Method not allowed" });
      return handleExtractV2(request, env);
    }
    if (pathname === "/v2/try") {
      if (request.method !== "POST") return json(405, { detail: "Method not allowed" });
      return handleTry(request, env);
    }
    if (pathname === "/v2/guest") {
      if (request.method !== "POST" && request.method !== "GET") return json(405, { detail: "Method not allowed" });
      return handleGuest(request, env);
    }
    if (pathname === "/v2/event") {
      if (request.method !== "POST") return json(405, { detail: "Method not allowed" });
      return handleEvent(request, env);
    }
    if (/^\/v2\/forward(ed)?(\/(reset|ack))?$/.test(pathname)) {
      const user = await webUser(request, env);
      if (!user) return json(401, { detail: "Unauthorized" });
      return handleForwardApi(request, env, await getOrCreateUser(env, user), pathname);
    }
    if (pathname === "/v2/me") {
      if (request.method !== "GET") return json(405, { detail: "Method not allowed" });
      return handleMe(request, env);
    }
    if (request.method === "POST" && pathname === "/v2/checkout") return handleCheckout(request, env);
    if (request.method === "POST" && pathname === "/v2/checkout/confirm") return handleCheckoutConfirm(request, env);
    if (request.method === "POST" && pathname === "/v2/billing-portal") return handlePortal(request, env);
    if (request.method === "POST" && pathname === "/stripe/webhook") return handleStripeWebhook(request, env);
    if (pathname === "/kofi/webhook") {
      if (request.method !== "POST") return json(405, { detail: "Method not allowed" });
      return handleKofi(request, env);
    }
    // Anything else is the website (static files; 404.html when there's no such file).
    if (env.ASSETS && !/^\/(v1|v2|kofi|stripe)\//.test(pathname)) return env.ASSETS.fetch(request);
    return json(404, { detail: "Not found" });
  },
};
