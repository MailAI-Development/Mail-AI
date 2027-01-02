/**
 * Forwarding address (proxy/forward.js): emails forwarded to <code>@in.mailai.uk are read on the server, and what
 * was found waits there until this browser collects it, saves it like any other email, and tells the server to
 * delete it.
 */
import { api } from "./account";
import type { Cargo, Vessel } from "./extract";

export type ForwardedItem = {
  id: number; received: string; from: string; subject: string;
  vessels: Vessel[]; cargoes: Cargo[];
  /** Instead of results: something to show, e.g. Gmail's forwarding confirmation. */
  notice: string | null;
};

/** This account's address, or null while forwarding isn't switched on. */
export async function forwardAddress(): Promise<string | null> {
  const res = await api("/v2/forward");
  if (res.status === 404) return null;
  if (!res.ok) throw new Error(`Couldn't load your forwarding address (${res.status})`);
  return ((await res.json()) as { address: string }).address;
}

/** A new address; the old one stops working. */
export async function newForwardAddress(): Promise<string> {
  const res = await api("/v2/forward/reset", { method: "POST" });
  if (!res.ok) throw new Error(`Couldn't make a new address (${res.status})`);
  return ((await res.json()) as { address: string }).address;
}

export async function collectForwarded(): Promise<ForwardedItem[]> {
  const res = await api("/v2/forwarded");
  if (!res.ok) return [];
  return ((await res.json()) as { items: ForwardedItem[] }).items;
}

export async function ackForwarded(ids: number[]): Promise<void> {
  if (!ids.length) return;
  await api("/v2/forwarded/ack", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ ids }) });
}

/** Saved emails from forwarding get ids that can't clash with Microsoft's message ids. */
export const forwardedId = (id: number) => `fwd-${id}`;
