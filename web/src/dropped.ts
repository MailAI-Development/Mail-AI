/**
 * Emails brought in without signing in: dragged from Outlook (.msg), saved as files (.eml, .msg, .txt) or pasted.
 * Everything is read here in the browser; only the subject and text go to the API for extraction.
 */

import type MsgReaderT from "@kenjiuno/msgreader";

export type Dropped = { id: string; received: string; from: string; subject: string; body: string };

export const ACCEPT = ".eml,.msg,.txt";

/** Same id for the same email, so dropping it twice doesn't use up the allowance twice. */
async function idOf(subject: string, body: string): Promise<string> {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`${subject}\n${body.trim()}`));
  return "drop-" + [...new Uint8Array(digest)].slice(0, 16).map((b) => b.toString(16).padStart(2, "0")).join("");
}

/** HTML body to text, keeping table cells and rows apart (position lists are often tables). */
export function htmlToText(html: string): string {
  const doc = new DOMParser().parseFromString(
    html.replace(/<\/(td|th)>/gi, "\t</$1>").replace(/<br\s*\/?>/gi, "\n").replace(/<\/(tr|p|div|li|h\d)>/gi, "\n</$1>"),
    "text/html",
  );
  doc.querySelectorAll("style,script,head").forEach((n) => n.remove());
  return (doc.body?.textContent ?? "").replace(/ /g, " ").replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
}

const iso = (d: string | Date | undefined | null) => {
  const t = d ? new Date(d) : null;
  return t && !isNaN(t.getTime()) ? t.toISOString() : new Date().toISOString();
};

async function fromEml(buf: ArrayBuffer): Promise<Omit<Dropped, "id">> {
  const { default: PostalMime } = await import("postal-mime"); // loaded only when needed
  const m = await PostalMime.parse(buf);
  const body = m.text?.trim() ? m.text : m.html ? htmlToText(m.html) : "";
  const from = m.from?.name || m.from?.address || "";
  return { subject: m.subject ?? "", body, from, received: iso(m.date) };
}

async function fromMsg(buf: ArrayBuffer): Promise<Omit<Dropped, "id">> {
  // A CommonJS package: depending on the bundler its class is `default` or `default.default`.
  const mod = (await import("@kenjiuno/msgreader")) as unknown as { default: typeof MsgReaderT & { default?: typeof MsgReaderT } };
  const MsgReader = mod.default.default ?? mod.default;
  const m = new MsgReader(buf).getFileData();
  if (m.error) throw new Error(m.error);
  const html = m.bodyHtml || (m.html ? new TextDecoder().decode(m.html) : "");
  const body = m.body?.trim() ? m.body : html ? htmlToText(html) : "";
  return {
    subject: m.subject ?? "",
    body,
    from: m.senderName || m.senderEmail || "",
    received: iso(m.messageDeliveryTime || m.clientSubmitTime || m.creationTime),
  };
}

/** Pasted or .txt text: the subject on the first line (optionally "Subject: ..."), then the email. */
export async function fromText(text: string, received = new Date().toISOString()): Promise<Dropped> {
  const raw = text.replace(/\r\n/g, "\n").trim();
  const first = raw.split("\n", 1)[0];
  // "Subject: ..." if given; otherwise a short first line is the subject (copying an open email in Outlook starts with it).
  const labelled = /^subject:/i.test(first);
  const subject = labelled ? first.replace(/^subject:\s*/i, "").trim() : first.trim().length <= 200 ? first.trim() : "";
  const body = labelled || subject ? raw.slice(first.length).trim() || raw : raw;
  return { id: await idOf(subject, body), received, from: "Pasted", subject, body };
}

/** Read one file into an email. Throws with a message fit to show next to the file name. */
export async function readFile(f: File): Promise<Dropped> {
  const name = f.name.toLowerCase();
  const buf = await f.arrayBuffer();
  if (name.endsWith(".txt")) return { ...(await fromText(new TextDecoder().decode(buf), iso(new Date(f.lastModified)))), from: f.name };
  let e: Omit<Dropped, "id">;
  if (name.endsWith(".msg")) e = await fromMsg(buf);
  else if (name.endsWith(".eml")) e = await fromEml(buf);
  else throw new Error("Not an email file (.msg, .eml or .txt)");
  if (!e.body.trim()) throw new Error("No text in this email");
  return { ...e, id: await idOf(e.subject, e.body) };
}
