/**
 * Tests for Matches (match.ts), the date windows it relies on (dates.ts) and the dev test data (testdata.ts).
 * Run: npm test (in web/). Each block follows a rule agreed with the broker; change the test with the rule.
 */
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { dateWindow } from "./dates";
import {
  ballastDays, checkSize, dwtWindow, findMatches, MAX_BALLAST, suitability, tolerance, wantedSizes, type Match,
} from "./match";
import { initZones, UNKNOWN, zoneFor } from "./zones";
import { testData } from "./testdata";
import { vesselViews, type VesselView } from "./VesselTable";
import { cargoViews, type CargoView } from "./CargoTable";
import type { Cargo } from "./extract";

// Fixed "today" for the date tests: 21 Dec 2026.
const RECEIVED = "2026-12-21T09:00:00Z";
const DAY = 864e5;
const local = (y: number, m: number, day: number) => new Date(y, m - 1, day).getTime();

// ── Builders: a vessel or cargo as the tables see it, with its zone already looked up ──

function vessel(p: Partial<VesselView> & { zone: string }): VesselView {
  return {
    name: "TEST", dwt_k: 60, built: 2015, open_location: "PORT", open_country: null, open_date: "1 JAN",
    key: `v-${Math.random()}`, received: RECEIVED, from: "", subject: "", webLink: "", dateKey: null, earlier: [], ...p,
  } as VesselView;
}

function cargo(p: Partial<CargoView> & { zone: string }): CargoView {
  return {
    kind: "voyage", account: null, cargo: "TEST", qty_min_k: null, qty_max_k: null, tolerance: null,
    load_location: "PORT", load_country: null, discharge_location: null, discharge_country: null, laycan: "1-10 JAN",
    vessel: null, duration: null, rates: null, commission: null, notes: null,
    key: `c-${Math.random()}`, received: RECEIVED, from: "", subject: "", webLink: "", dischargeZone: "", laycanKey: null, terms: null, earlier: [], ...p,
  } as CargoView;
}

const one = (v: VesselView, c: CargoView): Match | undefined => findMatches([v], [c])[0];

// ── Dates ───────────────────────────────────────────────────────────────

describe("dateWindow: first and last day of an open date or laycan", () => {
  const cases: [string, [number, number]][] = [
    ["22-24 DEC", [local(2026, 12, 22), local(2026, 12, 24)]],
    ["30 DEC-1 JAN", [local(2026, 12, 30), local(2027, 1, 1)]],
    ["25 DEC", [local(2026, 12, 25), local(2026, 12, 25)]],
    ["26/30 DEC", [local(2026, 12, 26), local(2026, 12, 30)]],
    ["EARLY JAN", [local(2027, 1, 1), local(2027, 1, 10)]],
    ["MID JAN", [local(2027, 1, 11), local(2027, 1, 20)]],
    ["END DEC", [local(2026, 12, 21), local(2026, 12, 31)]],
    ["1ST HALF JAN", [local(2027, 1, 1), local(2027, 1, 15)]],
    ["2ND HALF JAN", [local(2027, 1, 16), local(2027, 1, 31)]],
    ["JAN", [local(2027, 1, 1), local(2027, 1, 31)]],
    ["4 JAN ONWARDS", [local(2027, 1, 4), local(2027, 1, 18)]],
  ];
  it.each(cases)("%s", (s, want) => expect(dateWindow(s, RECEIVED)).toEqual(want));

  it("SPOT / PROMPT / PPT: the week after the email", () => {
    const today = local(2026, 12, 21);
    for (const s of ["SPOT", "PROMPT", "PPT"]) expect(dateWindow(s, RECEIVED)).toEqual([today, today + 7 * DAY]);
  });
  it("SPOT-5 JAN: from the email to 5 Jan", () => expect(dateWindow("SPOT-5 JAN", RECEIVED)).toEqual([local(2026, 12, 21), local(2027, 1, 5)]));
  it("unreadable or missing: null", () => {
    expect(dateWindow("TBA", RECEIVED)).toBeNull();
    expect(dateWindow(null, RECEIVED)).toBeNull();
  });
});

// ── Size ────────────────────────────────────────────────────────────────

describe("tolerance", () => {
  it("both ways", () => {
    for (const t of ["10% MOLOO", "10% MOLCO", "+/-10%", "10% MORE OR LESS", "10%", "10 PCT"]) expect(tolerance(t)).toEqual({ up: 0.1, down: 0.1 });
  });
  it("up only", () => expect(tolerance("5% MORE")).toEqual({ up: 0.05, down: 0 }));
  it("down only", () => expect(tolerance("10% LESS")).toEqual({ up: 0, down: 0.1 }));
  it("none", () => {
    expect(tolerance(null)).toEqual({ up: 0, down: 0 });
    expect(tolerance("MOLOO")).toEqual({ up: 0, down: 0 }); // no figure
  });
});

describe("dwtWindow: smallest cargo less tolerance + 1.5K, to largest plus tolerance + 10K", () => {
  const w = (qty_min_k: number | null, qty_max_k: number | null, t: string | null) => dwtWindow({ qty_min_k, qty_max_k, tolerance: t });
  it("50,000 mt 10% MOLOO -> 46.5-65K (the broker's example)", () => expect(w(50, 50, "10% MOLOO")).toEqual([46.5, 65]));
  it("50K +/-10% -> 46.5-65K", () => expect(w(50, 50, "+/-10%")).toEqual([46.5, 65]));
  it("50K 10% MORE -> 51.5-65K", () => expect(w(50, 50, "10% MORE")).toEqual([51.5, 65]));
  it("50K 10% LESS -> 46.5-60K", () => expect(w(50, 50, "10% LESS")).toEqual([46.5, 60]));
  it("33-35K, no tolerance -> 34.5-45K", () => expect(w(33, 35, null)).toEqual([34.5, 45]));
  it("only one figure given -> used for both ends", () => expect(w(null, 30, null)).toEqual([31.5, 40]));
  it("no quantity -> null", () => expect(w(null, null, null)).toBeNull());
});

describe("checkSize against a quantity (50K 10% MOLOO: fits 46.5-65K, close 44.5-70K)", () => {
  const c = { kind: "voyage", qty_min_k: 50, qty_max_k: 50, tolerance: "10% MOLOO", vessel: null } as Cargo;
  it.each([
    [44, "no"], [45, "near"], [46, "near"], [47, "ok"], [56, "ok"], [65, "ok"], [66, "near"], [70, "near"], [71, "no"],
  ] as const)("%iK -> %s", (dwt, verdict) => expect(checkSize(dwt, c).verdict).toBe(verdict));
  it("no DWT -> unknown", () => expect(checkSize(null, c).verdict).toBe("unknown"));
});

describe("wantedSizes and checkSize for time charters", () => {
  it.each([
    ["SUPRAMAX / ULTRAMAX, GEARED", [[50, 60], [60, 67]]],
    ["SUPRA/ULTRA", [[50, 60], [60, 67]]],
    ["KMX/PMX", [[80, 85], [65, 80]]],
    ["HANDYSIZE", [[25, 40]]],
    ["POST PANAMAX", [[85, 100]]],
    ["CAPESIZE", [[120, 210]]],
    ["50-64K DWT", [[50, 64]]],
    ["MAX 80K DWT", [[0, 80]]],
    ["MIN 50K DWT", [[50, 400]]],
    ["60K DWT", [[55, 65]]],
    ["GEARED, MAX 15 YRS", []], // an age limit isn't a size
  ] as const)("%s", (s, want) => expect(wantedSizes(s)).toEqual(want));

  const tc = (vessel: string | null) => ({ kind: "time_charter", qty_min_k: null, qty_max_k: null, tolerance: null, vessel }) as Cargo;
  it("fits within a class", () => expect(checkSize(63, tc("SUPRAMAX / ULTRAMAX")).verdict).toBe("ok"));
  it("within 3K of a class is close", () => {
    expect(checkSize(69, tc("SUPRAMAX / ULTRAMAX")).verdict).toBe("near");
    expect(checkSize(47, tc("SUPRAMAX / ULTRAMAX")).verdict).toBe("near");
  });
  it("further out is out", () => expect(checkSize(71, tc("SUPRAMAX / ULTRAMAX")).verdict).toBe("no"));
  it("MAX 80K: 80 fits, 82 close, 84 out", () => {
    expect(checkSize(80, tc("MAX 80K DWT")).verdict).toBe("ok");
    expect(checkSize(82, tc("MAX 80K DWT")).verdict).toBe("near");
    expect(checkSize(84, tc("MAX 80K DWT")).verdict).toBe("no");
  });
  it("no size wanted -> unknown", () => expect(checkSize(60, tc(null)).verdict).toBe("unknown"));
});

// ── Ballast ─────────────────────────────────────────────────────────────

describe("ballastDays", () => {
  it("same zone: 0-4 days", () => expect(ballastDays("E.MED", "E.MED")).toEqual([0, 4]));
  it("West Africa to Brazil: 10-14 days (the broker's example)", () => expect(ballastDays("WAFC", "ECSA")).toEqual([10, 14]));
  it("is the same both ways", () => {
    for (const [a, b] of [["SEAS", "FE"], ["USG", "CONTI"], ["ECSA", "SAFC"], ["FE", "CONTI"]]) expect(ballastDays(a, b)).toEqual(ballastDays(b, a));
  });
  it("adds up legs (Far East to the Continent, via Suez: 30-44)", () => expect(ballastDays("FE", "CONTI")).toEqual([30, 44]));
  it("unknown zone: null", () => {
    expect(ballastDays(UNKNOWN, "FE")).toBeNull();
    expect(ballastDays("FE", "")).toBeNull();
  });
});

describe("MAX_BALLAST: under 70K at most 20 days, 70K and over at most 35", () => {
  it("69K -> 20", () => expect(MAX_BALLAST(69)).toBe(20));
  it("70K -> 35", () => expect(MAX_BALLAST(70)).toBe(35));
  it("no DWT -> 35 (nothing lost on a missing number)", () => expect(MAX_BALLAST(null)).toBe(35));
});

describe("ballast limits in matching (strict, against the estimate)", () => {
  // A time charter "MAX 80K DWT" with a wide laycan, so only the ballast decides.
  const order = (zone: string) => cargo({ kind: "time_charter", zone, vessel: "MAX 90K DWT", laycan: "1 JAN-28 FEB" });
  const ship = (dwt: number, zone: string) => vessel({ dwt_k: dwt, zone, open_date: "1 JAN" });
  it("Continent to the Gulf (~21 days): 69K out, 70K in", () => {
    expect(one(ship(69, "CONTI"), order("PG"))).toBeUndefined();
    expect(one(ship(70, "CONTI"), order("PG"))).toBeDefined();
  });
  it("Brazil to the Far East (35 days): 70K just in", () => expect(one(ship(70, "ECSA"), order("FE"))).toBeDefined());
  it("Far East to the Continent (37 days): out at any size", () => expect(one(ship(80, "FE"), order("CONTI"))).toBeUndefined());
  it("up to 10 days fits; longer is a long ballast (close)", () => {
    expect(one(ship(60, "SEAS"), order("FE"))!.ballast.verdict).toBe("ok"); // 6-8 days
    const long = one(ship(60, "ECSA"), order("SAFC"))!.ballast; // 10-14 days
    expect(long.verdict).toBe("near");
    expect(long.text).toContain("long ballast");
  });
});

// ── Timing ──────────────────────────────────────────────────────────────

describe("timing: open date + ballast against the laycan", () => {
  // Same zone (0-4 days' ballast), a 60K ship for a 55K cargo, laycan 10-15 JAN.
  const order = cargo({ zone: "CONTI", qty_min_k: 55, qty_max_k: 55, laycan: "10-15 JAN" });
  const at = (open_date: string) => one(vessel({ zone: "CONTI", open_date }), order);

  it("arrives within the laycan: fits", () => expect(at("10 JAN")!.timing.verdict).toBe("ok"));
  it("arrives early, within 3 days: close", () => {
    const t = at("3 JAN")!.timing; // arrives 3-7 JAN: 3-7 days before
    expect(t.verdict).toBe("near");
  });
  it("arrives well before: still close, would slow down or wait", () => {
    const t = at("20 DEC")!.timing;
    expect(t.verdict).toBe("near");
    expect(t.text).toContain("would slow down or wait");
  });
  it("up to 3 days late (best case): close, with the range of days", () => {
    const t = at("17 JAN")!.timing; // arrives 17-21 JAN: 2-6 days after
    expect(t.verdict).toBe("near");
    expect(t.text).toContain("2–6 days after laycan");
  });
  it("exactly 3 days late at best: still close", () => expect(at("18 JAN")!.timing.verdict).toBe("near"));
  it("more than 3 days late: left out", () => expect(at("19 JAN")).toBeUndefined());
  it("days outside the laycan are a range, best to worst case", () => {
    const tight = cargo({ zone: "CONTI", qty_min_k: 55, qty_max_k: 55, laycan: "10 JAN" });
    const t = one(vessel({ zone: "CONTI", open_date: "11 JAN" }), tight)!.timing; // arrives 11-15 JAN
    expect(t.text).toContain("1–5 days after laycan");
  });
  it("zone unknown: assumes up to 10 days' ballast and says so", () => {
    const t = one(vessel({ zone: UNKNOWN, open_date: "5 JAN" }), order)!.timing;
    expect(t.text).toContain("assuming ≤10 days' ballast");
  });
  it("no open date or laycan: unknown", () => {
    expect(one(vessel({ zone: "CONTI", open_date: null }), order)!.timing.verdict).toBe("unknown");
    expect(one(vessel({ zone: "CONTI", open_date: "10 JAN" }), cargo({ zone: "CONTI", qty_min_k: 55, qty_max_k: 55, laycan: null }))!.timing.verdict).toBe("unknown");
  });
});

// ── Matching overall ────────────────────────────────────────────────────

describe("findMatches", () => {
  const order = cargo({ zone: "CONTI", qty_min_k: 55, qty_max_k: 55, laycan: "10-15 JAN" });
  it("one unknown is kept, two are left out", () => {
    expect(one(vessel({ zone: "CONTI", dwt_k: null, open_date: "10 JAN" }), order)).toBeDefined(); // size unknown
    expect(one(vessel({ zone: "CONTI", dwt_k: null, open_date: null }), order)).toBeUndefined(); // size + timing unknown
  });
  it("any check that fails leaves the pair out", () => expect(one(vessel({ zone: "CONTI", dwt_k: 30, open_date: "10 JAN" }), order)).toBeUndefined());
  it("ranks by score, then shortest ballast", () => {
    const near = vessel({ name: "NEAR", zone: "CONTI", open_date: "10 JAN" }); // all fit
    const baltic = vessel({ name: "BALTIC", zone: "BALTIC", open_date: "8 JAN" }); // all fit, 2-4 days' ballast
    const big = vessel({ name: "BIG", zone: "CONTI", dwt_k: 66, open_date: "10 JAN" }); // size close
    const names = findMatches([big, baltic, near], [order]).map((m) => m.vessel.name);
    expect(names).toEqual(["NEAR", "BALTIC", "BIG"]);
  });
});

describe("suitability", () => {
  it.each([[6, "Best fit"], [5, "Strong"], [4, "Good"], [3, "Possible"], [2, "Possible"]] as const)("%i -> %s", (score, label) =>
    expect(suitability(score).label).toBe(label));
});

// ── The dev test data, end to end (real zone lookup, grouping as in the tables) ──

describe("testdata.ts end to end", () => {
  initZones(JSON.parse(readFileSync(new URL("../public/zones.json", import.meta.url), "utf8")));
  const { emails } = testData();
  const z = { zonesReady: true, rowZones: {} };
  const vessels = vesselViews(emails, z);
  const cargoes = cargoViews(emails, z);
  const matches = findMatches(vessels, cargoes);
  const pair = (cargoName: string, vesselName: string) =>
    matches.find((m) => m.cargo.cargo === cargoName && m.vessel.name === vesselName);

  it("every port has a zone, except the ones meant to be unknown", () => {
    const unknownVessels = vessels.filter((v) => v.zone === UNKNOWN).map((v) => v.name);
    const unknownCargoes = cargoes.filter((c) => c.zone === UNKNOWN).map((c) => c.load_location);
    expect(unknownVessels).toEqual(["FOXTROT SKY"]);
    expect(unknownCargoes).toEqual(["MADE-UP PORT"]);
    expect(zoneFor("ROUEN", "FR")).toBe("CONTI");
  });
  it("the same vessel in two emails is one row, with its DWT from the first", () => {
    const alpha = vessels.filter((v) => v.name.replace(/[^A-Z]/g, "") === "ALPHASTAR");
    expect(alpha).toHaveLength(1);
    expect(alpha[0].open_location).toBe("KLAIPEDA"); // latest position
    expect(alpha[0].dwt_k).toBe(58);
  });
  it("the same order from two brokers is one row", () => expect(cargoes.filter((c) => c.cargo === "WHEAT")).toHaveLength(1));
  it("size edges against the 50K 10% MOLOO wheat", () => {
    expect(pair("WHEAT", "TEST EDGE 44")).toBeUndefined();
    expect(pair("WHEAT", "TEST EDGE 45")!.size.verdict).toBe("near");
    expect(pair("WHEAT", "TEST EDGE 47")!.size.verdict).toBe("ok");
    expect(pair("WHEAT", "TEST EDGE 65")!.size.verdict).toBe("ok");
    expect(pair("WHEAT", "TEST EDGE 70")!.size.verdict).toBe("near");
    expect(pair("WHEAT", "TEST EDGE 71")).toBeUndefined();
  });
  it("69K vs 70K for the Jebel Ali time charter (Continent to the Gulf)", () => {
    const gulf = matches.filter((m) => m.cargo.account === "GULFLINE").map((m) => m.vessel.name);
    expect(gulf).toContain("OSCAR CROWN");
    expect(gulf).not.toContain("NOVEMBER LYRE");
  });
  it("the cape takes the iron ore", () => expect(pair("IRON ORE", "SIERRA TITAN")!.score).toBe(6));
  it("nothing in the list fails a check", () => {
    for (const m of matches) for (const c of [m.size, m.ballast, m.timing]) expect(c.verdict).not.toBe("no");
  });
});
