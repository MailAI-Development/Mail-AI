/**
 * Dev only: a bigger made-up set of vessels and cargo orders for testing Matches, edge cases included.
 * Loaded with the "Load test data (dev)" button in drag-in mode, or /?try&test, under `npm run dev`; never in the live build.
 * Results are written here (no extraction), so every run is the same. Dates are relative to today.
 *
 * Edge cases:
 *   Size: 50K 10% MOLOO takes 46.5–65K (close: 44.5K–70K): TEST EDGE 44 (out), 45 / 46 (close), 47 / 65 (fit), 66 / 70 (close), 71 (out).
 *         "5% MORE" (up only), "+/-10%", "10% LESS" (down only), no tolerance, a quantity range, no quantity at all.
 *         Time charters: "SUPRAMAX / ULTRAMAX", "MAX 80K DWT", "50-64K DWT", "KMX/PMX", no size given. A 180K cape.
 *   Ballast: 69K vs 70K from the Continent to the Gulf (~21 days: over 20, under 35); long ballasts; unknown zones.
 *   Timing: SPOT laycan, "PPT" open date, "EARLY <month>", laycan far ahead (early arrivals), no laycan, no open date.
 *   Data: no DWT, unknown port, the same vessel in two emails (ALPHA STAR / ALPHA-STAR), the same order from two brokers.
 */
import type { Cargo, Vessel } from "./extract";
import type { StoredEmail } from "./store";

const MON = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
function day(n: number) {
  const d = new Date();
  d.setDate(d.getDate() + n);
  return { d: d.getDate(), m: MON[d.getMonth()] };
}
const one = (n: number) => `${day(n).d} ${day(n).m}`;
function range(a: number, b: number) {
  const x = day(a), y = day(b);
  return x.m === y.m ? `${x.d}-${y.d} ${x.m}` : `${x.d} ${x.m}-${y.d} ${y.m}`;
}
const ago = (hours: number) => new Date(Date.now() - hours * 3600e3).toISOString();

const v = (name: string, dwt_k: number | null, built: number | null, open_location: string | null, open_country: string | null, open_date: string | null): Vessel =>
  ({ name, dwt_k, built, open_location, open_country, open_date });

const c = (x: Partial<Cargo> & Pick<Cargo, "kind">): Cargo => ({
  account: null, cargo: null, qty_min_k: null, qty_max_k: null, tolerance: null, load_location: null, load_country: null,
  discharge_location: null, discharge_country: null, laycan: null, vessel: null, duration: null, rates: null, commission: null, notes: null,
  ...x,
});

type Raw = Omit<StoredEmail, "webLink"> & { body: string };

/** A readable "email" for each set, so "See the emails it read" shows what's being tested. */
const vesselLine = (x: Vessel) =>
  `MV ${x.name} ${x.dwt_k != null ? `${x.dwt_k}K` : "(no DWT)"}/${x.built ?? "?"} OPEN ${x.open_location ?? "(no port)"}${x.open_country ? ` ${x.open_country}` : ""} ${x.open_date ?? "(no date)"}`;
const cargoLine = (x: Cargo) =>
  [
    x.kind === "time_charter" ? "TC" : "VOY",
    x.account && `ACC ${x.account}`,
    x.qty_max_k != null ? `${x.qty_min_k != null && x.qty_min_k !== x.qty_max_k ? `${x.qty_min_k}-` : ""}${x.qty_max_k}K` : "(no qty)",
    x.tolerance,
    x.cargo,
    `${x.kind === "time_charter" ? "DELY" : ""} ${x.load_location ?? "(no port)"}${x.discharge_location ? ` / ${x.discharge_location}` : ""}`.trim(),
    x.laycan ?? "(no laycan)",
    x.vessel,
    x.notes && `[${x.notes}]`,
  ].filter(Boolean).join(" - ");

function mail(id: string, hours: number, from: string, subject: string, vessels: Vessel[], cargoes: Cargo[]): Raw {
  const body = [...vessels.map(vesselLine), ...cargoes.map(cargoLine)].join("\n");
  return { id, received: ago(hours), from, subject, body, vessels, cargoes };
}

function build(): Raw[] {
  return [
    mail("test-v1", 30, "Test desk (dev)", "TEST: supras / ultras, Europe and Black Sea", [
      v("ALPHA STAR", 58, 2015, "GDANSK", "PL", one(5)),
      v("BRAVO WAVE", 63, 2019, "ROTTERDAM", "NL", range(6, 8)),
      v("CHARLIE ROSE", 56, 2011, "CONSTANTA", "RO", one(4)),
      v("DELTA PEARL", 61, 2017, "ODESSA", "UA", "PPT"),
      v("ECHO BAY", null, 2014, "ISKENDERUN", "TR", one(7)), // no DWT
      v("FOXTROT SKY", 57, 2012, "TBA", null, one(9)), // unknown port
      v("GOLF MERIDIAN", 64, 2020, "SANTOS", "BR", one(3)),
      v("HOTEL KESTREL", 60, 2016, "SINGAPORE", "SG", null), // no open date
    ], []),
    mail("test-v2", 28, "Test desk (dev)", "TEST: handies, Americas and Africa", [
      v("INDIA TERN", 38, 2014, "HOUSTON", "US", one(6)),
      v("JULIET COVE", 35, 2009, "NEW ORLEANS", "US", `EARLY ${day(14).m}`),
      v("KILO GRACE", 33, 2010, "LAGOS", "NG", one(2)),
      v("LIMA HERON", 37, 2013, "DURBAN", "ZA", range(10, 12)),
      v("MIKE SPARROW", 36, 2012, "MOMBASA", "KE", one(8)),
    ], []),
    mail("test-v3", 26, "Test desk (dev)", "TEST: panamax / kamsarmax / cape", [
      v("NOVEMBER LYRE", 69, 2008, "ROTTERDAM", "NL", one(4)), // 69K: 20-day ballast limit
      v("OSCAR CROWN", 70, 2009, "ROTTERDAM", "NL", one(4)), // 70K: 35-day limit
      v("PAPA FIELD", 82, 2018, "QINGDAO", "CN", one(10)),
      v("QUEBEC LANTERN", 81, 2015, "PARADIP", "IN", one(12)),
      v("ROMEO ALBATROSS", 76, 2010, "NEWCASTLE", "AU", one(6)),
      v("SIERRA TITAN", 180, 2016, "PORT HEDLAND", "AU", one(5)),
      v("TANGO NORTH", 79, 2013, "RICHARDS BAY", "ZA", range(28, 30)),
    ], []),
    mail("test-v4", 24, "Test desk (dev)", "TEST: size edges for 50K 10% MOLOO (46.5-65K)", [
      v("TEST EDGE 44", 44, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 45", 45, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 46", 46, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 47", 47, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 65", 65, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 66", 66, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 70", 70, 2012, "LE HAVRE", "FR", one(9)),
      v("TEST EDGE 71", 71, 2012, "LE HAVRE", "FR", one(9)),
    ], []),
    mail("test-v5", 3, "Test desk (dev)", "RE: TEST: supras / ultras - update", [
      v("ALPHA-STAR", null, null, "KLAIPEDA", "LT", one(8)), // same vessel, new position: DWT comes from the first email
    ], []),
    mail("test-c1", 20, "Test brokers (dev)", "TEST: voyage orders", [], [
      c({ kind: "voyage", account: "GRAINCO", cargo: "WHEAT", qty_min_k: 50, qty_max_k: 50, tolerance: "10% MOLOO",
          load_location: "ROUEN", load_country: "FR", discharge_location: "ALGIERS", discharge_country: "DZ", laycan: range(8, 14), notes: "SIZE EDGES" }),
      c({ kind: "voyage", cargo: "CORN", qty_min_k: 60, qty_max_k: 60, tolerance: "5% MORE",
          load_location: "CONSTANTA", load_country: "RO", discharge_location: "DAMIETTA", discharge_country: "EG", laycan: range(5, 10) }),
      c({ kind: "voyage", cargo: "SOYBEANS", qty_min_k: 63, qty_max_k: 66, tolerance: "+/-10%",
          load_location: "SANTOS", load_country: "BR", discharge_location: "QINGDAO", discharge_country: "CN", laycan: range(10, 20) }),
      c({ kind: "voyage", cargo: "COAL", qty_min_k: 50, qty_max_k: 55, tolerance: "10% LESS",
          load_location: "SAMARINDA", load_country: "ID", discharge_location: "KRISHNAPATNAM", discharge_country: "IN", laycan: "SPOT" }),
      c({ kind: "voyage", account: "ORELINE", cargo: "IRON ORE", qty_min_k: 170, qty_max_k: 170, tolerance: "10% MOLOO",
          load_location: "PORT HEDLAND", load_country: "AU", discharge_location: "QINGDAO", discharge_country: "CN", laycan: range(4, 8) }),
      c({ kind: "voyage", cargo: "GRAINS", load_location: "HOUSTON", load_country: "US", discharge_location: "CARTAGENA", discharge_country: "CO",
          laycan: `END ${day(10).m}`, notes: "NO QUANTITY" }),
      c({ kind: "voyage", cargo: "STEEL COILS", qty_min_k: 30, qty_max_k: 30,
          load_location: "ANTWERP", load_country: "BE", discharge_location: "HOUSTON", discharge_country: "US", notes: "NO LAYCAN" }),
      c({ kind: "voyage", cargo: "FERTILIZERS", qty_min_k: 35, qty_max_k: 35,
          load_location: "MADE-UP PORT", discharge_location: "LAGOS", discharge_country: "NG", laycan: range(6, 12), notes: "UNKNOWN LOAD PORT" }),
      c({ kind: "voyage", cargo: "COAL", qty_min_k: 80, qty_max_k: 80, tolerance: "10% MOLOO",
          load_location: "RICHARDS BAY", load_country: "ZA", discharge_location: "PARADIP", discharge_country: "IN", laycan: range(60, 70), notes: "LAYCAN FAR AHEAD" }),
    ]),
    mail("test-c2", 18, "Test brokers (dev)", "TEST: time charters", [], [
      c({ kind: "time_charter", account: "STEELWAY", cargo: "STEELS", load_location: "GDANSK", load_country: "PL",
          discharge_location: "WORLDWIDE", laycan: range(6, 10), vessel: "SUPRAMAX / ULTRAMAX, GEARED", duration: "40-45 DAYS" }),
      c({ kind: "time_charter", account: "GULFLINE", load_location: "JEBEL ALI", load_country: "AE", discharge_location: "SINGAPORE-JAPAN",
          laycan: range(24, 32), vessel: "MAX 80K DWT", duration: "30-35 DAYS", notes: "69K VS 70K BALLAST LIMIT" }),
      c({ kind: "time_charter", load_location: "PARADIP", load_country: "IN", discharge_location: "CHINA", laycan: range(10, 16), vessel: "50-64K DWT" }),
      c({ kind: "time_charter", load_location: "SINGAPORE", load_country: "SG", discharge_location: "WORLDWIDE", laycan: range(3, 7), notes: "NO SIZE GIVEN" }),
      c({ kind: "time_charter", cargo: "COAL", load_location: "PORT HEDLAND", load_country: "AU", discharge_location: "CHINA",
          laycan: range(10, 16), vessel: "KMX/PMX" }),
    ]),
    mail("test-c3", 2, "Other brokers (dev)", "TEST: same wheat order from another broker", [], [
      c({ kind: "voyage", account: "GRAINCO", cargo: "WHEAT", qty_min_k: 50, qty_max_k: 50, tolerance: "10% MOLOO",
          load_location: "ROUEN", load_country: "FR", discharge_location: "ALGIERS", discharge_country: "DZ", laycan: range(8, 14) }),
    ]),
  ];
}

/** Same shape as sample(): the raw text (to show what went in) and the saved emails (what the tables show). */
export function testData(): { raw: Raw[]; emails: StoredEmail[] } {
  const raw = build();
  return { raw, emails: raw.map(({ body: _, ...e }) => ({ ...e, webLink: "" })) };
}
