import { api, LimitError, type Status } from "./account";

export type Vessel = {
  name: string;
  dwt_k: number | null;
  built: number | null;
  open_location: string | null;
  open_country?: string | null; // ISO code; absent from older API versions
  open_date: string | null;
};

/** A cargo order: a voyage (cargo port to port) or a time charter (delivery / redelivery). */
export type Cargo = {
  kind: "voyage" | "time_charter";
  account: string | null;
  cargo: string | null;
  qty_min_k: number | null;
  qty_max_k: number | null;
  tolerance: string | null;
  load_location: string | null; // voyage: load port(s); time charter: delivery
  load_country: string | null;
  discharge_location: string | null; // voyage: discharge port(s); time charter: redelivery
  discharge_country: string | null;
  laycan: string | null;
  vessel: string | null; // the ship wanted
  duration: string | null;
  rates: string | null;
  commission: string | null;
  notes: string | null;
};

export type Extracted = { vessels: Vessel[]; cargoes: Cargo[] };

// Cheap local check before spending an API call: does this look like a position list or a cargo order?
const SIGNALS = [
  /\bM\.?\s?V\b/,
  /\bDWT\b/i,
  /\bO\s*\/\s*A\b/i,
  /\bopen(ing)?\b/i,
  /\b(tonnage|positions?|open list)\b/i,
  /\b(bulk carrier|handy(size)?|supramax|ultramax|panamax|kamsarmax|capesize)\b/i,
  /\b\d{2,3}\s?K\b/,
  // cargo orders
  /\b(pls|please|kindly|kly)\s+(offer|propose|ppse|pps|ppose)\b/i,
  /\b(laycan|l\/c|a\/c|acct?|redel(y|ivery)?|dely|tct)\b/i,
  /\b(pwwd|shinc|s?shex|fhex|eiu|moloo|addcom|adcom)\b/i,
];

export function looksRelevant(subject: string, body: string): boolean {
  const head = subject + "\n" + body.split(/\r?\n/, 100).join("\n");
  return SIGNALS.some((re) => re.test(head));
}

/** Extract open vessel positions and cargo orders from one email via the Mail AI API. Throws LimitError when blocked. */
export async function extractEmail(subject: string, body: string): Promise<Extracted> {
  for (let attempt = 0; attempt < 3; attempt++) {
    const res = await api("/v2/extract", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ subject, body }),
    });
    if (res.ok) {
      const j = (await res.json()) as Partial<Extracted>;
      return { vessels: j.vessels ?? [], cargoes: j.cargoes ?? [] };
    }
    if (res.status === 402 || res.status === 429) {
      const b = (await res.json()) as { detail: "expired" | "daily_cap"; status: Status };
      throw new LimitError(b.detail, b.status);
    }
    if (res.status === 400) throw new Error("Email too large or unreadable");
    if (attempt < 2) await new Promise((r) => setTimeout(r, 1000 * 2 ** attempt));
    else throw new Error(`Extraction failed (${res.status})`);
  }
  return { vessels: [], cargoes: [] };
}

/** Run fn over items with at most `limit` in flight. */
export async function pool<T>(items: T[], limit: number, fn: (item: T) => Promise<void>): Promise<void> {
  let i = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (i < items.length) await fn(items[i++]);
  });
  await Promise.all(workers);
}
