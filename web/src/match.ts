/**
 * Vessels to cargoes: a simple, explainable match on what a broker checks first.
 *   Size: the vessel's DWT against the cargo quantity with its tolerance (or, for a time charter, the size wanted).
 *   Ballast: roughly how many days the vessel needs to sail from its open zone to the load (or delivery) zone,
 *   with a strict limit by size: under 70K DWT at most 20 days, 70K and over at most 35.
 *   Timing: open date + ballast, against the laycan. Arriving early is close (the owner can slow down or wait);
 *   up to 3 days late is close; later than that is out.
 * Everything is approximate on purpose: it's better to show a few vessels too many than to lose a good one.
 * Each check fits, is close, fails, or can't be judged (something missing). A pair that fails any check
 * isn't a match; nor is one that can't be judged on more than one. Matches are ranked by how well they fit.
 */
import type { Cargo } from "./extract";
import { fmtK } from "./num";
import { dateWindow } from "./dates";
import { UNKNOWN } from "./zones";
import type { VesselView } from "./VesselTable";
import type { CargoView } from "./CargoTable";

export type Verdict = "ok" | "near" | "no" | "unknown";
/** `text` is the full reason (hover, alerts, Excel); `short` is what the table cell shows. */
export type Check = { verdict: Verdict; text: string; short: string };
export type Match = { vessel: VesselView; cargo: CargoView; size: Check; ballast: Check; timing: Check; ballastDays: [number, number] | null; score: number };

const DAY = 864e5;
const k = (n: number) => `${fmtK(n)}K`;

// ── Size ────────────────────────────────────────────────────────────────

/** The tolerance on a quantity: "10% MOLOO" or "+/-10%" both ways, "10% MORE" up only, "5% LESS" down only. */
export function tolerance(t: string | null): { up: number; down: number } {
  const m = t?.toUpperCase().match(/(\d+(?:\.\d+)?)\s*(?:%|PCT|PC)/);
  if (!m) return { up: 0, down: 0 };
  const p = Number(m[1]) / 100;
  const u = t!.toUpperCase();
  const both = /\+\s*\/\s*-|MOL|MORE\s+OR\s+LESS|MORE\/LESS/.test(u);
  if (!both && /\bMORE\b/.test(u)) return { up: p, down: 0 };
  if (!both && /\bLESS\b/.test(u)) return { up: 0, down: p };
  return { up: p, down: p };
}

/**
 * DWT (thousands) that suits a quantity: from the smallest cargo (less the tolerance) + 1.5K, to the largest
 * (plus the tolerance) + 10K. "50,000 MT 10% MOLOO": 45K–55K of cargo, so 46.5K–65K DWT.
 */
export function dwtWindow(c: Pick<Cargo, "qty_min_k" | "qty_max_k" | "tolerance">): [number, number] | null {
  const qMin = c.qty_min_k ?? c.qty_max_k;
  const qMax = c.qty_max_k ?? c.qty_min_k;
  if (qMin == null || qMax == null) return null;
  const { up, down } = tolerance(c.tolerance);
  return [qMin * (1 - down) + 1.5, qMax * (1 + up) + 10];
}

// Usual DWT ranges (thousands) of the size names used in cargo orders.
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
// Longer names first so SUPRAMAX isn't read as SUPRA + MAX.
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
  if (dwt == null) return { verdict: "unknown", text: "Vessel size not given", short: "Not given" };
  const w = dwtWindow(c);
  if (w) {
    const [lo, hi] = w;
    const range = `${k(lo)}–${k(hi)}`;
    if (dwt >= lo && dwt <= hi) return { verdict: "ok", text: `${fmtK(dwt)}K fits ${range}`, short: "Fits" };
    if (dwt >= lo - 2 && dwt <= hi + 5) return { verdict: "near", text: `${fmtK(dwt)}K is just outside ${range}`, short: "Just outside" };
    return { verdict: "no", text: `${fmtK(dwt)}K is outside ${range}`, short: "Doesn't fit" };
  }
  const sizes = wantedSizes(c.vessel);
  if (!sizes.length) return { verdict: "unknown", text: "Size wanted not given", short: "Not given" };
  const wanted = c.vessel!.split(",")[0].trim();
  if (sizes.some(([lo, hi]) => dwt >= lo && dwt <= hi)) return { verdict: "ok", text: `${fmtK(dwt)}K fits ${wanted}`, short: "Fits" };
  if (sizes.some(([lo, hi]) => dwt >= lo - 3 && dwt <= hi + 3)) return { verdict: "near", text: `${fmtK(dwt)}K is just outside ${wanted}`, short: "Just outside" };
  return { verdict: "no", text: `${fmtK(dwt)}K doesn't fit ${wanted}`, short: "Doesn't fit" };
}

// ── Ballast ─────────────────────────────────────────────────────────────

/**
 * Rough sailing days (about 13 knots, ~310 nm a day) between neighbouring zones, centre to centre.
 * Longer trips are the shortest path through these legs. Zones are big and uneven (two ports in one zone can be
 * days apart, two in different zones next door), so this is a first approximation, to be replaced by port distances.
 */
const LEGS: [string, string, number][] = [
  // Europe and the Med
  ["CONTI", "BALTIC", 3], ["CONTI", "W.MED", 6], ["W.MED", "C.MED", 2], ["C.MED", "E.MED", 2], ["MED", "C.MED", 1],
  ["MED", "W.MED", 2], ["MED", "E.MED", 2], ["E.MED", "CIS", 8], // CIS: the Caspian, via the Black Sea and the Volga-Don
  // Suez, Indian Ocean, Asia
  ["E.MED", "RED SEA", 4], ["RED SEA", "PG", 7], ["RED SEA", "EAFC", 7], ["RED SEA", "WCI", 8], ["PG", "WCI", 4],
  ["WCI", "ECI", 5], ["EAFC", "WCI", 8], ["ECI", "SEAS", 5], ["SEAS", "RED SEA", 16], ["SEAS", "FE", 7],
  ["SEAS", "AUS", 9], ["FE", "AUS", 13], ["FE", "USWC", 16],
  // Africa
  ["SAFC", "EAFC", 5], ["SAFC", "WAFC", 10], ["SAFC", "WCI", 13], ["SAFC", "SEAS", 16], ["SAFC", "AUS", 14],
  ["WAFC", "W.MED", 9], ["WAFC", "CONTI", 12],
  // The Americas
  ["USWC", "WCCA", 6], ["WCCA", "WCSA", 7], ["WCCA", "CARRIBEAN", 2], ["CARRIBEAN", "USG", 4], ["USG", "USEC", 6],
  ["CARRIBEAN", "USEC", 5], ["CARRIBEAN", "NCSA", 3], ["NCSA", "ECSA", 10], ["NCSA", "CONTI", 14],
  ["USEC", "CONTI", 11], ["USEC", "W.MED", 10],
  // Across the South Atlantic
  ["ECSA", "WAFC", 12], ["ECSA", "SAFC", 12], ["ECSA", "CONTI", 17], ["ECSA", "W.MED", 15],
];

let shortest: Map<string, number> | null = null;
function sailingDays(a: string, b: string): number | null {
  if (!shortest) {
    // Floyd–Warshall over ~25 zones, once.
    const zones = [...new Set(LEGS.flatMap(([x, y]) => [x, y]))];
    const d = new Map<string, number>();
    const at = (x: string, y: string) => d.get(`${x}|${y}`) ?? Infinity;
    zones.forEach((z) => d.set(`${z}|${z}`, 0));
    for (const [x, y, n] of LEGS) {
      d.set(`${x}|${y}`, Math.min(at(x, y), n));
      d.set(`${y}|${x}`, Math.min(at(y, x), n));
    }
    for (const m of zones) for (const x of zones) for (const y of zones) if (at(x, m) + at(m, y) < at(x, y)) d.set(`${x}|${y}`, at(x, m) + at(m, y));
    shortest = d;
  }
  const n = shortest.get(`${a}|${b}`);
  return n == null || n === Infinity ? null : n;
}

/** Days to sail from one zone to another, as a range: 0–4 within a zone, ±20% between zones. null if a zone is unknown. */
export function ballastDays(from: string, to: string): [number, number] | null {
  if (!from || !to || from === UNKNOWN || to === UNKNOWN) return null;
  if (from === to) return [0, 4];
  const d = sailingDays(from, to);
  return d == null ? null : [Math.max(1, Math.round(d * 0.8)), Math.round(d * 1.2)];
}

/**
 * The longest ballast worth it, in days: under 70K DWT 20, 70K and over 35 (bigger ships trade further).
 * Strict, against the table's estimate (the middle of the range). Size not given: the larger limit, so nothing is lost.
 */
export const MAX_BALLAST = (dwt: number | null) => (dwt != null && dwt < 70 ? 20 : 35);

function checkBallast(v: VesselView, c: CargoView, days: [number, number] | null): Check {
  const to = c.kind === "time_charter" ? "delivery" : "load";
  if (!v.zone || v.zone === UNKNOWN) return { verdict: "unknown", text: "Vessel's open zone unknown", short: "Zone unknown" };
  if (!c.zone || c.zone === UNKNOWN) return { verdict: "unknown", text: `${to === "load" ? "Load" : "Delivery"} zone unknown`, short: "Zone unknown" };
  if (!days) return { verdict: "unknown", text: `No sailing time for ${v.zone} to ${c.zone}`, short: "Unknown" };
  const [lo, hi] = days;
  const text = v.zone === c.zone ? `Same zone, ~${lo}–${hi} days` : `${v.zone} to ${c.zone}, ~${lo}–${hi} days`;
  const estimate = v.zone === c.zone ? 2 : sailingDays(v.zone, c.zone)!;
  const max = MAX_BALLAST(v.dwt_k);
  const span = `${lo}–${hi} days`;
  if (estimate > max) return { verdict: "no", text: `${text}: over ${max} days`, short: "Too far" };
  if (hi <= 10) return { verdict: "ok", text, short: span };
  return { verdict: "near", text: `${text} (long ballast)`, short: `Long, ${span}` };
}

// ── Timing ──────────────────────────────────────────────────────────────

const SLACK = 3; // days either side of the laycan that still count
const MON = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
const fmt = (t: number) => `${new Date(t).getDate()} ${MON[new Date(t).getMonth()]}`;
const fmtRange = ([a, b]: [number, number]) => (fmt(a) === fmt(b) ? fmt(a) : new Date(a).getMonth() === new Date(b).getMonth() ? `${new Date(a).getDate()}–${fmt(b)}` : `${fmt(a)}–${fmt(b)}`);
const plural = (n: number) => `${n} day${n === 1 ? "" : "s"}`;
/** "1 day", "1–3 days": how far outside the laycan, from the best to the worst case of the arrival window. */
const daysRange = (a: number, b: number) => (a === b ? plural(a) : `${a}–${b} days`);

/** When the vessel could reach the load port (open date + ballast), against the laycan give or take 3 days. Early is close, up to 3 days late is close, later is out. */
function checkTiming(v: VesselView, c: CargoView, days: [number, number] | null): Check {
  const open = dateWindow(v.open_date, v.received);
  const laycan = dateWindow(c.laycan, c.received);
  if (!open) return { verdict: "unknown", text: "Open date not given", short: "Not given" };
  if (!laycan) return { verdict: "unknown", text: "Laycan not given", short: "Not given" };
  const [lo, hi] = days ?? [0, 10]; // zone unknown: allow up to 10 days
  const arrive: [number, number] = [open[0] + lo * DAY, open[1] + hi * DAY];
  const [ls, le] = laycan;
  const when = `Arrives ~${fmtRange(arrive)}${days ? "" : " (assuming ≤10 days' ballast)"}`;
  if (arrive[1] >= ls && arrive[0] <= le) return { verdict: "ok", text: when, short: "On time" };
  // Outside the laycan: the verdict goes by the best case (the nearest end of the arrival window), the text gives both.
  if (arrive[0] > le) {
    const late = Math.round((arrive[0] - le) / DAY);
    const text = `${when}, ${daysRange(late, Math.round((arrive[1] - le) / DAY))} after laycan`;
    return { verdict: late <= SLACK ? "near" : "no", text, short: `${plural(late)} late` };
  }
  const early = Math.round((ls - arrive[1]) / DAY);
  const text = `${when}, ${daysRange(early, Math.round((ls - arrive[0]) / DAY))} before laycan`;
  return { verdict: "near", text: `${text}${early > SLACK ? " (would slow down or wait)" : ""}`, short: `${plural(early)} early` };
}

// ── Matching ────────────────────────────────────────────────────────────

const POINTS: Record<Verdict, number> = { ok: 2, near: 1, unknown: 0, no: -99 };
export const MAX_SCORE = 6;

/** How suitable a match is, from its score (2 a check that fits, 1 one that's close, 0 one that can't be judged; 6 at most). */
export function suitability(score: number): { label: string; tier: "best" | "strong" | "good" | "possible" } {
  if (score >= 6) return { label: "Best fit", tier: "best" };
  if (score === 5) return { label: "Strong", tier: "strong" };
  if (score === 4) return { label: "Good", tier: "good" };
  return { label: "Possible", tier: "possible" };
}

/** Every vessel–cargo pair that could work, best first (then the shortest ballast). `include`: only these pairs (e.g. tracked ones). */
export function findMatches(vessels: VesselView[], cargoes: CargoView[], include?: (v: VesselView, c: CargoView) => boolean): Match[] {
  const out: Match[] = [];
  for (const cargo of cargoes)
    for (const vessel of vessels) {
      if (include && !include(vessel, cargo)) continue;
      const days = ballastDays(vessel.zone, cargo.zone);
      const size = checkSize(vessel.dwt_k, cargo);
      const ballast = checkBallast(vessel, cargo, days);
      const timing = checkTiming(vessel, cargo, days);
      const checks = [size, ballast, timing];
      if (checks.some((c) => c.verdict === "no") || checks.filter((c) => c.verdict === "unknown").length > 1) continue;
      out.push({ vessel, cargo, size, ballast, timing, ballastDays: days, score: checks.reduce((n, c) => n + POINTS[c.verdict], 0) });
    }
  return out.sort((a, b) => b.score - a.score || (a.ballastDays?.[0] ?? 99) - (b.ballastDays?.[0] ?? 99));
}
