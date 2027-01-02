/** Anonymous usage counts: tells POST /v2/event that a step happened, nothing about who (no cookie, no ID).
 *  Same rules as the website's count.js: only on mailai.uk, and never in a browser opened once with ?nocount. */
export type CountEvent = "app_signed_out" | "app_guest" | "app_sample" | "signin_click" | "app_signed_in" | "plans_open" | "checkout_start";

const q = window.location.search;
try {
  if (/[?&]nocount\b/.test(q)) localStorage.setItem("mailai-nocount", "1");
  if (/[?&]count\b/.test(q)) localStorage.removeItem("mailai-nocount");
} catch {}

function off(): boolean {
  try {
    return window.location.hostname !== "mailai.uk" || localStorage.getItem("mailai-nocount") === "1";
  } catch {
    return true;
  }
}

/** once: at most once per tab session, so reloads and re-renders don't add to it. */
export function count(name: CountEvent, once = false): void {
  if (off()) return;
  try {
    if (once) {
      if (sessionStorage.getItem(`mailai-counted:${name}`)) return;
      sessionStorage.setItem(`mailai-counted:${name}`, "1");
    }
    navigator.sendBeacon("/v2/event", new Blob([JSON.stringify({ e: name })], { type: "text/plain" }));
  } catch {}
}
