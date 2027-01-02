/**
 * Homepage "Try it" box: matches what was pasted against a made-up sample market, using the app's own zones and
 * matching (match.ts), so the ranking is exactly the app's. Built to /app/trymatch.js (vite.config.ts) and loaded
 * by website/try.js, which calls window.mailaiTryMatches(result) after an extraction.
 * Dates are relative to today, so the sample market never looks stale.
 */
import type { Cargo, Vessel } from "./extract";
import { findMatches, suitability, type Check } from "./match";
import { loadZones, zoneFor } from "./zones";
import type { VesselView } from "./VesselTable";
import type { CargoView } from "./CargoTable";

const MON = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
function day(n: number) {
  const d = new Date();
  d.setDate(d.getDate() + n);
  return { d: d.getDate(), m: MON[d.getMonth()] };
}
/** "8-12 JAN", or "30 JAN-3 FEB" across a month end. */
function range(a: number, b: number) {
  const x = day(a), y = day(b);
  return x.m === y.m ? `${x.d}-${y.d} ${x.m}` : `${x.d} ${x.m}-${y.d} ${y.m}`;
}

const v = (name: string, dwt_k: number, built: number, open_location: string, open_country: string, a: number, b: number): Vessel =>
  ({ name, dwt_k, built, open_location, open_country, open_date: range(a, b) });

const c = (cargo: string, qty: number, load_location: string, load_country: string, discharge_location: string, discharge_country: string, a: number, b: number): Cargo => ({
  kind: "voyage", account: null, cargo, qty_min_k: qty, qty_max_k: qty, tolerance: "10%", load_location, load_country,
  discharge_location, discharge_country, laycan: range(a, b), vessel: null, duration: null, rates: null, commission: null, notes: null,
});

/** The sample market: cargoes and open vessels spread over the main dry bulk zones and sizes. */
function market(): { vessels: Vessel[]; cargoes: Cargo[] } {
  return {
    cargoes: [
      c("WHEAT", 30, "ROUEN", "FR", "ALEXANDRIA", "EG", 7, 13),
      c("WHEAT", 28, "CONSTANTA", "RO", "DAMIETTA", "EG", 5, 10),
      c("STEEL COILS", 32, "ISKENDERUN", "TR", "HOUSTON", "US", 6, 12),
      c("ROCK PHOSPHATE", 35, "JORF LASFAR", "MA", "PARADIP", "IN", 8, 14),
      c("SOYABEAN MEAL", 33, "PARANAGUA", "BR", "RAVENNA", "IT", 10, 18),
      c("MAIZE", 60, "SANTOS", "BR", "QINGDAO", "CN", 12, 20),
      c("PETCOKE", 55, "HOUSTON", "US", "ISKENDERUN", "TR", 8, 15),
      c("COAL", 55, "RICHARDS BAY", "ZA", "KRISHNAPATNAM", "IN", 9, 16),
      c("COAL", 55, "SAMARINDA", "ID", "KRISHNAPATNAM", "IN", 4, 10),
      c("STEELS", 35, "TIANJIN", "CN", "JEBEL ALI", "AE", 6, 12),
      c("COAL", 75, "NEWCASTLE", "AU", "MIZUSHIMA", "JP", 10, 18),
      c("LIMESTONE", 50, "MINA SAQR", "AE", "CHATTOGRAM", "BD", 5, 11),
      c("BAUXITE", 45, "KAMSAR", "GN", "DUNKIRK", "FR", 12, 20),
    ],
    vessels: [
      v("AURORA KESTREL", 63, 2019, "SINGAPORE", "SG", 3, 5),
      v("NORTHWIND BAY", 61, 2016, "QINGDAO", "CN", 4, 7),
      v("TIDAL GRACE", 38, 2015, "PARANAGUA", "BR", 8, 10),
      v("CORAL HERON", 36, 2011, "HOUSTON", "US", 5, 7),
      v("BLUE SPARROW", 37, 2014, "MERSIN", "TR", 4, 7),
      v("CAPE ORCHID", 57, 2017, "DURBAN", "ZA", 6, 9),
      v("LUNA MARIS", 43, 2018, "VALENCIA", "ES", 5, 9),
      v("BALTIC ROSE", 37, 2013, "ROTTERDAM", "NL", 6, 9),
      v("SILVER MERIDIAN", 58, 2012, "PORT KLANG", "MY", 2, 4),
      v("KESTREL DAWN", 82, 2020, "GLADSTONE", "AU", 7, 11),
      v("ORIENT PEARL", 56, 2015, "FUJAIRAH", "AE", 3, 6),
      v("SANTOS STAR", 76, 2014, "RIO GRANDE", "BR", 9, 14),
    ],
  };
}

const now = () => new Date().toISOString();
const base = (key: string) => ({ key, received: now(), from: "", subject: "", webLink: "" });
const asVessel = (x: Vessel, key: string): VesselView => ({ ...x, ...base(key), zone: zoneFor(x.open_location, x.open_country), dateKey: null, earlier: [] });
const asCargo = (x: Cargo, key: string): CargoView => ({
  ...x, ...base(key), zone: zoneFor(x.load_location, x.load_country), dischargeZone: zoneFor(x.discharge_location, x.discharge_country),
  laycanKey: null, terms: null, earlier: [],
});

export type TryMatch = {
  rank: number;
  suitability: string;
  best: boolean;
  /** The pasted vessel or cargo this is for, and the sample one it matches. */
  yours: string;
  theirs: string;
  theirsPlace: string;
  theirsZone: string;
  theirsDate: string;
  checks: { verdict: Check["verdict"]; text: string; short: string }[];
};
export type TrySide = { title: string; head: string; rows: TryMatch[] };

const qtyName = (x: Cargo) => `${x.cargo || (x.kind === "time_charter" ? "TIME CHARTER" : "CARGO")}${x.qty_max_k != null ? ` ${x.qty_max_k}K` : ""}`;
const vesselName = (x: Vessel) => `${x.name}${x.dwt_k != null ? ` ${x.dwt_k}K` : ""}`;
const LIMIT = 6;

/** Sample matches for what was pasted: cargoes for its vessels, vessels for its cargoes. Best first. */
export async function tryMatches(data: { vessels?: Vessel[]; cargoes?: Cargo[] }): Promise<TrySide[]> {
  await loadZones();
  const m = market();
  const out: TrySide[] = [];
  const mine = { vessels: (data.vessels || []).map((x, i) => asVessel(x, `p-v${i}`)), cargoes: (data.cargoes || []).map((x, i) => asCargo(x, `p-c${i}`)) };
  const checks = (s: { size: Check; ballast: Check; timing: Check }) => [s.size, s.ballast, s.timing].map((k) => ({ verdict: k.verdict, text: k.text, short: k.short }));

  if (mine.vessels.length) {
    const found = findMatches(mine.vessels, m.cargoes.map((x, i) => asCargo(x, `s-c${i}`))).slice(0, LIMIT);
    out.push({
      title: "Sample cargoes for your vessels", head: "Cargo",
      rows: found.map((x, i) => ({
        rank: i + 1, suitability: suitability(x.score).label, best: x.score >= 6, yours: vesselName(x.vessel), theirs: qtyName(x.cargo),
        theirsPlace: x.cargo.load_location || "", theirsZone: x.cargo.zone, theirsDate: x.cargo.laycan || "", checks: checks(x),
      })),
    });
  }
  if (mine.cargoes.length) {
    const found = findMatches(m.vessels.map((x, i) => asVessel(x, `s-v${i}`)), mine.cargoes).slice(0, LIMIT);
    out.push({
      title: "Sample vessels for your cargoes", head: "Vessel",
      rows: found.map((x, i) => ({
        rank: i + 1, suitability: suitability(x.score).label, best: x.score >= 6, yours: qtyName(x.cargo), theirs: vesselName(x.vessel),
        theirsPlace: x.vessel.open_location || "", theirsZone: x.vessel.zone, theirsDate: x.vessel.open_date || "", checks: checks(x),
      })),
    });
  }
  return out;
}

(window as unknown as { mailaiTryMatches: typeof tryMatches }).mailaiTryMatches = tryMatches;
