/**
 * Vessels to cargoes: a simple, explainable match on three things a broker checks first.
 *   Size: the vessel's DWT against the cargo quantity (or, for a time charter, the size of ship wanted).
 *   Date: the vessel's open date against the laycan.
 *   Area: the vessel's open zone against the load (or delivery) zone.
 * Each check fits, is close, fails, or can't be judged (something missing). A pair that fails any check
 * isn't a match; nor is one that can't be judged on more than one. Matches are ranked by how well they fit.
 */
import type { Cargo } from "./extract";
import { dateWindow } from "./dates";
import { UNKNOWN } from "./zones";
import type { VesselView } from "./VesselTable";
import type { CargoView } from "./CargoTable";

export type Verdict = "ok" | "near" | "no" | "unknown";
export type Check = { verdict: Verdict; text: string };
export type Match = { vessel: VesselView; cargo: CargoView; size: Check; date: Check; area: Check; score: number };

const DAY = 864e5;

// ── Size ────────────────────────────────────────────────────────────────

/** Share of DWT a ship can load (the rest is bunkers, stores, constants). */
const INTAKE = 0.95;

// Usual DWT ranges (thousands) of the size names used in cargo orders. Longer names first so SUPRAMAX isn't read as SUPRA + MAX.
const CLASSES: [RegExp, number, number][] = [
  [/^(HANDYSIZE|HANDY|HDY)$/, 25, 40],
  [/^(HANDYMAX|HMAX|HMX)$/, 40, 50],
  [/^(SUPRAMAX|SUPRA|SMX)$/, 50, 60],
  [/^(ULTRAMAX|ULTRA|UMX)$/, 60, 67],
  [/^(PANAMAX|PMX)$/, 65, 80],
  [/^(KAMSARMAX|KMX)$/, 80, 85],
  [/^POST ?PANAMAX$/, 85, 100],
  [/^(MINI ?CAPE|LME)$/, 100, 120],
  [/^(CAPESIZE|CAPE)$/, 120, 210],
];
const CLASS_RE = /\b(HANDYSIZE|HANDYMAX|HANDY|HDY|HMAX|HMX|SUPRAMAX|SUPRA|SMX|ULTRAMAX|ULTRA|UMX|KAMSARMAX|KMX|POST ?PANAMAX|PANAMAX|PMX|MINI ?CAPE|LME|CAPESIZE|CAPE)\b/g;

/** DWT ranges (thousands) a "ship wanted" line allows: "SUPRAMAX / ULTRAMAX", "MAX 80K DWT", "50-64K DWT". Empty if it doesn't say. */
export function wantedSizes(wanted: string | null): [number, number][] {
  if (!wanted) return [];
  const u = wanted.toUpperCase();
  const range = u.match(/\b(\d{2,3})\s*(?:-|TO|\/)\s*(\d{2,3})\s*K\b/);
  if (range) return [[Number(range[1]), Number(range[2])]];
  const max = u.match(/\bMAX\.?\s*(\d{2,3})\s*K\b/);
  const min = u.match(/\bMIN\.?\s*(\d{2,3})\s*K\b/);
  if (max || min) return [[min ? Number(min[1]) : 0, max ? Number(max[1]) : 400]];
  const sizes = [...u.matchAll(CLASS_RE)].map((m) => CLASSES.find(([re]) => re.test(m[1].replace(/\s+/g, " ")))!).map(([, lo, hi]) => [lo, hi] as [number, number]);
  if (sizes.length) return sizes;
  const one = u.match(/\b(\d{2,3})\s*K\s*DWT\b/);
  return one ? [[Number(one[1]) - 5, Number(one[1]) + 5]] : [];
}

export function checkSize(dwt: number | null, c: Cargo): Check {
  if (dwt == null) return { verdict: "unknown", text: "Vessel size not given" };
  const qMin = c.qty_min_k ?? c.qty_max_k;
  const qMax = c.qty_max_k ?? c.qty_min_k;
  if (qMin != null && qMax != null) {
    const intake = Math.round(dwt * INTAKE);
    const qty = qMin === qMax ? `${qMax}K` : `${qMin}–${qMax}K`;
    const big = dwt > (qMax / INTAKE) * 1.3; // much more ship than cargo: usually not worth it
    if (intake >= qMin && !big) return { verdict: "ok", text: `${dwt}K takes ${qty}` };
    if (intake < qMin && intake >= qMin * 0.9) return { verdict: "near", text: `${dwt}K is a little small for ${qty}` };
    if (big && dwt <= (qMax / INTAKE) * 1.6) return { verdict: "near", text: `${dwt}K is large for ${qty}` };
    return { verdict: "no", text: intake < qMin ? `${dwt}K is too small for ${qty}` : `${dwt}K is too large for ${qty}` };
  }
  const sizes = wantedSizes(c.vessel);
  if (!sizes.length) return { verdict: "unknown", text: "Size wanted not given" };
  const wanted = c.vessel!.split(",")[0].trim();
  if (sizes.some(([lo, hi]) => dwt >= lo && dwt <= hi)) return { verdict: "ok", text: `${dwt}K fits ${wanted}` };
  if (sizes.some(([lo, hi]) => dwt >= lo - 3 && dwt <= hi + 3)) return { verdict: "near", text: `${dwt}K is just outside ${wanted}` };
  return { verdict: "no", text: `${dwt}K doesn't fit ${wanted}` };
}

// ── Date ────────────────────────────────────────────────────────────────

const days = (ms: number) => Math.round(ms / DAY);
const plural = (n: number) => `${n} day${n === 1 ? "" : "s"}`;

/** The vessel should open by the end of the laycan, and not long before it starts (it would sit idle). */
export function checkDate(v: VesselView, c: CargoView): Check {
  const open = dateWindow(v.open_date, v.received);
  const laycan = dateWindow(c.laycan, c.received);
  if (!open) return { verdict: "unknown", text: "Open date not given" };
  if (!laycan) return { verdict: "unknown", text: "Laycan not given" };
  const [os] = open;
  const [ls, le] = laycan;
  const late = days(os - le);
  const early = days(ls - os);
  if (late > 0) return late <= 3 ? { verdict: "near", text: `Opens ${plural(late)} after laycan` } : { verdict: "no", text: `Opens ${plural(late)} after laycan` };
  if (early > 10) return early <= 21 ? { verdict: "near", text: `Opens ${plural(early)} before laycan` } : { verdict: "no", text: `Opens ${plural(early)} before laycan` };
  return { verdict: "ok", text: early > 0 ? `Opens ${plural(early)} before laycan` : "Opens within laycan" };
}

// ── Area ────────────────────────────────────────────────────────────────

// Zones a ship can ballast between in a few days. Kept short on purpose: anything else is "a different area".
const NEAR: [string, string][] = [
  ["BALTIC", "CONTI"], ["W.MED", "C.MED"], ["C.MED", "E.MED"], ["MED", "W.MED"], ["MED", "C.MED"], ["MED", "E.MED"],
  ["E.MED", "CIS"], ["E.MED", "RED SEA"], ["RED SEA", "PG"], ["PG", "WCI"], ["WCI", "ECI"], ["ECI", "SEAS"],
  ["SEAS", "FE"], ["SEAS", "AUS"], ["USG", "USEC"], ["USG", "CARRIBEAN"], ["USEC", "CARRIBEAN"], ["CARRIBEAN", "NCSA"],
  ["NCSA", "ECSA"], ["USWC", "WCCA"], ["WCCA", "WCSA"], ["SAFC", "EAFC"], ["SAFC", "WAFC"], ["EAFC", "RED SEA"],
];
const near = (a: string, b: string) => NEAR.some(([x, y]) => (x === a && y === b) || (x === b && y === a));

export function checkArea(v: VesselView, c: CargoView): Check {
  const tc = c.kind === "time_charter";
  if (!v.zone || v.zone === UNKNOWN) return { verdict: "unknown", text: "Vessel's open zone unknown" };
  if (!c.zone || c.zone === UNKNOWN) return { verdict: "unknown", text: tc ? "Delivery zone unknown" : "Load zone unknown" };
  if (v.zone === c.zone) return { verdict: "ok", text: `Both ${v.zone}` };
  if (near(v.zone, c.zone)) return { verdict: "near", text: `${v.zone}, next to ${c.zone}` };
  return { verdict: "no", text: `${v.zone}, not ${c.zone}` };
}

// ── Matching ────────────────────────────────────────────────────────────

const POINTS: Record<Verdict, number> = { ok: 2, near: 1, unknown: 0, no: -99 };

/** Every vessel–cargo pair that could work, best first. */
export function findMatches(vessels: VesselView[], cargoes: CargoView[]): Match[] {
  const out: Match[] = [];
  for (const cargo of cargoes)
    for (const vessel of vessels) {
      const size = checkSize(vessel.dwt_k, cargo);
      const date = checkDate(vessel, cargo);
      const area = checkArea(vessel, cargo);
      const checks = [size, date, area];
      if (checks.some((k) => k.verdict === "no") || checks.filter((k) => k.verdict === "unknown").length > 1) continue;
      out.push({ vessel, cargo, size, date, area, score: checks.reduce((n, k) => n + POINTS[k.verdict], 0) });
    }
  return out.sort((a, b) => b.score - a.score);
}
