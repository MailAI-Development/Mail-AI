/** Tests for tracking (tracking.ts): segments, what a watch covers, and when a new match raises an alert. */
import { describe, expect, it } from "vitest";
import { cargoSegments, coversCargo, coversVessel, describeGroup, empty, pairKey, recordMatches, vesselSegment, type Saved, type Watch } from "./tracking";
import { findMatches, type Match } from "./match";
import { cargoKey, type CargoView } from "./CargoTable";
import { vesselKey, type VesselView } from "./VesselTable";

const RECEIVED = "2026-12-21T09:00:00Z";
let n = 0;

function vessel(p: Partial<VesselView> & { zone: string }): VesselView {
  return {
    name: `SHIP ${n++}`, dwt_k: 58, built: 2015, open_location: "PORT", open_country: null, open_date: "10 JAN",
    key: `v-${n}`, received: RECEIVED, from: "", subject: "", webLink: "", dateKey: null, earlier: [], ...p,
  } as VesselView;
}
function cargo(p: Partial<CargoView> & { zone: string }): CargoView {
  return {
    kind: "voyage", account: null, cargo: `CARGO ${n++}`, qty_min_k: 50, qty_max_k: 50, tolerance: null, load_location: "PORT", load_country: null,
    discharge_location: null, discharge_country: null, laycan: "10-15 JAN", vessel: null, duration: null, rates: null, commission: null, notes: null,
    key: `c-${n}`, received: RECEIVED, from: "", subject: "", webLink: "", dischargeZone: "", laycanKey: null, terms: null, earlier: [], ...p,
  } as CargoView;
}
const watch = (p: Partial<Watch> & Pick<Watch, "side">): Watch =>
  ({ id: `w${n++}`, label: "", segments: [], zones: [], alerts: true, alertMin: 5, created: 0, ...p });

describe("segments", () => {
  it.each([[38, "Handysize"], [45, "Handymax"], [58, "Supramax"], [63, "Ultramax"], [76, "Panamax"], [82, "Kamsarmax"], [95, "Post-Panamax"], [180, "Capesize"]] as const)(
    "%iK -> %s", (dwt, seg) => expect(vesselSegment(dwt)).toBe(seg));
  it("edges belong to the segment above (60K is Ultramax, 67K Panamax)", () => {
    expect(vesselSegment(60)).toBe("Ultramax");
    expect(vesselSegment(67)).toBe("Panamax");
  });
  it("no DWT: no segment", () => expect(vesselSegment(null)).toBeNull());
  it("a cargo suits the segments its DWT window overlaps (50K 10% MOLOO: 46.5-65K)", () =>
    expect(cargoSegments(cargo({ zone: "CONTI", qty_min_k: 50, qty_max_k: 50, tolerance: "10% MOLOO" }))).toEqual(["Handymax", "Supramax", "Ultramax"]));
  it("a time charter suits the size wanted", () =>
    expect(cargoSegments(cargo({ zone: "FE", kind: "time_charter", qty_min_k: null, qty_max_k: null, vessel: "SUPRAMAX / ULTRAMAX" }))).toEqual(["Supramax", "Ultramax"]));
  it("no size at all: no segment", () => expect(cargoSegments(cargo({ zone: "FE", qty_min_k: null, qty_max_k: null }))).toEqual([]));
});

describe("what a watch covers", () => {
  it("one vessel, by name (whatever its spelling: ALPHA-STAR = ALPHA STAR)", () => {
    const w = watch({ side: "vessel", key: vesselKey(vessel({ zone: "FE", name: "ALPHA STAR" })) });
    expect(coversVessel(w, vessel({ zone: "SEAS", name: "ALPHA-STAR" }))).toBe(true);
    expect(coversVessel(w, vessel({ zone: "SEAS", name: "BETA STAR" }))).toBe(false);
  });
  it("one cargo order", () => {
    const c = cargo({ zone: "CONTI", cargo: "WHEAT" });
    expect(coversCargo(watch({ side: "cargo", key: cargoKey(c) }), c)).toBe(true);
  });
  it("a group by segment and zone", () => {
    const w = watch({ side: "vessel", segments: ["Supramax", "Ultramax"], zones: ["FE", "SEAS"] });
    expect(coversVessel(w, vessel({ zone: "FE", dwt_k: 58 }))).toBe(true);
    expect(coversVessel(w, vessel({ zone: "FE", dwt_k: 82 }))).toBe(false); // Kamsarmax
    expect(coversVessel(w, vessel({ zone: "CONTI", dwt_k: 58 }))).toBe(false);
  });
  it("an empty segment or zone list means any", () => {
    expect(coversVessel(watch({ side: "vessel", zones: ["FE"] }), vessel({ zone: "FE", dwt_k: 180 }))).toBe(true);
    expect(coversCargo(watch({ side: "cargo" }), cargo({ zone: "ECSA" }))).toBe(true);
  });
  it("a vessel watch never covers cargoes, and the other way round", () => {
    expect(coversCargo(watch({ side: "vessel" }), cargo({ zone: "FE" }))).toBe(false);
    expect(coversVessel(watch({ side: "cargo" }), vessel({ zone: "FE" }))).toBe(false);
  });
  it("describes a group in plain words", () => {
    expect(describeGroup("vessel", ["Supramax"], ["FE"])).toBe("Supramax vessels open in FE");
    expect(describeGroup("cargo", [], [])).toBe("All sizes cargoes loading in any zone");
  });
});

describe("alerts for new matches", () => {
  // A cargo in CONTI and ships that fit it to different degrees.
  const order = cargo({ zone: "CONTI", cargo: "WHEAT" });
  const best = vessel({ zone: "CONTI", name: "BEST" }); // all three fit: 6
  const good = vessel({ zone: "CONTI", name: "GOOD", dwt_k: 50, open_date: "17 JAN" }); // size close (fits 51.5-60K), 2 days late: 4
  const state = (watches: Watch[]): Saved => ({ ...empty(), watches, lastViewed: 0 });
  const match = (v: VesselView): Match[] => findMatches([v], [order]);
  const T0 = 1_000_000_000_000;

  it("matches already there when tracking starts don't alert", () => {
    const s = state([watch({ side: "cargo", key: cargoKey(order) })]);
    expect(recordMatches(s, match(best), T0).alerts).toHaveLength(0);
  });
  it("a new match later alerts once", () => {
    const s = state([watch({ side: "cargo", key: cargoKey(order) })]);
    recordMatches(s, [], T0); // tracking starts, nothing matches yet
    const first = recordMatches(s, match(best), T0 + 60e3);
    expect(first.alerts.map((m) => m.vessel.name)).toEqual(["BEST"]);
    expect(recordMatches(s, match(best), T0 + 120e3).alerts).toHaveLength(0); // seen
  });
  it("one setting for everything: only at or above its level (default Strong: 5)", () => {
    expect(match(good)[0].score).toBe(4);
    const s = state([watch({ side: "cargo", key: cargoKey(order) })]);
    recordMatches(s, [], T0);
    expect(recordMatches(s, match(good), T0 + 60e3).alerts).toHaveLength(0);
    const lower = { ...state([watch({ side: "cargo", key: cargoKey(order) })]), alertMin: 4 };
    recordMatches(lower, [], T0);
    expect(recordMatches(lower, match(good), T0 + 60e3).alerts).toHaveLength(1);
  });
  it("one setting for everything, turned off: no alerts", () => {
    const s = { ...state([watch({ side: "cargo", key: cargoKey(order) })]), alertAll: false };
    recordMatches(s, [], T0);
    expect(recordMatches(s, match(best), T0 + 60e3).alerts).toHaveLength(0);
  });
  it("a watch's own setting counts only when alerts are chosen for each", () => {
    const own = [watch({ side: "cargo", key: cargoKey(order), alerts: false })];
    const shared = state(own.map((w) => ({ ...w })));
    recordMatches(shared, [], T0);
    expect(recordMatches(shared, match(best), T0 + 60e3).alerts).toHaveLength(1); // the one setting (on) applies
    const each = { ...state(own.map((w) => ({ ...w }))), customAlerts: true };
    recordMatches(each, [], T0);
    expect(recordMatches(each, match(best), T0 + 60e3).alerts).toHaveLength(0); // its own (off) applies
  });
  it("alerts chosen for each: its own level", () => {
    const s = { ...state([watch({ side: "cargo", key: cargoKey(order), alertMin: 4 })]), customAlerts: true };
    recordMatches(s, [], T0);
    expect(recordMatches(s, match(good), T0 + 60e3).alerts).toHaveLength(1);
  });
  it("a group watch alerts for vessels that turn up later", () => {
    const s = state([watch({ side: "vessel", segments: ["Supramax"], zones: ["CONTI"] })]);
    recordMatches(s, [], T0);
    expect(recordMatches(s, match(best), T0 + 60e3).alerts).toHaveLength(1);
  });
  it("matches there before tracking aren't 'new'; later ones are", () => {
    const s = state([watch({ side: "cargo", key: cargoKey(order) })]);
    recordMatches(s, match(best), T0);
    expect(s.firstSeen[pairKey(match(best)[0])]).toBeLessThan(0); // baseline
    recordMatches(s, [...match(best), ...match(good)], T0 + 60e3);
    expect(s.firstSeen[pairKey(match(good)[0])]).toBe(T0 + 60e3);
  });
  it("pairs not matched for a month are forgotten", () => {
    const s = state([watch({ side: "cargo", key: cargoKey(order) })]);
    recordMatches(s, [], T0);
    recordMatches(s, match(best), T0 + 1);
    recordMatches(s, [], T0 + 31 * 864e5);
    expect(Object.keys(s.firstSeen)).toHaveLength(0);
  });
});
