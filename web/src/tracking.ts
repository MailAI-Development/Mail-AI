/**
 * Tracking for Matches: brokers choose the vessels and cargoes they want matches for (specific ones, or a group by
 * segment and zone), and Mail AI keeps matching them as emails come in, alerting on new matches that are good enough.
 * Everything is kept in this browser (localStorage), per account, like the rest of the data.
 */
import { useCallback, useEffect, useRef, useState } from "react";
import type { CargoView } from "./CargoTable";
import { cargoKey } from "./CargoTable";
import type { VesselView } from "./VesselTable";
import { vesselKey } from "./VesselTable";
import { dwtWindow, suitability, wantedSizes, type Match } from "./match";

// ── Segments ────────────────────────────────────────────────────────────

/** Dry bulk size segments (DWT, thousands, from inclusive, to exclusive). */
export const SEGMENTS: [string, number, number][] = [
  ["Handysize", 10, 40],
  ["Handymax", 40, 50],
  ["Supramax", 50, 60],
  ["Ultramax", 60, 67],
  ["Panamax", 67, 80],
  ["Kamsarmax", 80, 85],
  ["Post-Panamax", 85, 100],
  ["Capesize", 100, 400],
];

export function vesselSegment(dwt: number | null): string | null {
  if (dwt == null) return null;
  return SEGMENTS.find(([, lo, hi]) => dwt >= lo && dwt < hi)?.[0] ?? null;
}

/** The segments a cargo order suits: those its DWT window (or the size wanted) overlaps. */
export function cargoSegments(c: CargoView): string[] {
  const w = dwtWindow(c);
  const ranges = w ? [w] : wantedSizes(c.vessel);
  return SEGMENTS.filter(([, lo, hi]) => ranges.some(([a, b]) => a < hi && b > lo)).map(([name]) => name);
}

// ── Watches ─────────────────────────────────────────────────────────────

/** Suitability levels to show or alert on, by the lowest score that counts. */
export const LEVELS: [number, string][] = [
  [6, "Best fit only"],
  [5, "Strong and better"],
  [4, "Good and better"],
  [2, "Everything"],
];
export const DEFAULT_MIN = 5; // alerts: Strong and better
export const SHOW_MIN = 6; // shown: Best fit only, to start with

/**
 * Something tracked: one vessel or cargo (`key`), or a group of them by segment and zone (a vessel's open zone,
 * a cargo's load or delivery zone). An empty list means any. Its own `alerts` / `alertMin` apply only when alerts are
 * set for each one (`customAlerts`); otherwise the one setting for everything tracked does.
 */
export type Watch = {
  id: string;
  side: "vessel" | "cargo";
  key?: string;
  label: string;
  segments: string[];
  zones: string[];
  alerts: boolean;
  alertMin: number;
  created: number;
};

export const sideKey = (side: Watch["side"], item: VesselView | CargoView) =>
  side === "vessel" ? vesselKey(item as VesselView) : cargoKey(item as CargoView);

export function describeGroup(side: Watch["side"], segments: string[], zones: string[]): string {
  const size = segments.length ? segments.join(" / ") : "All sizes";
  const where = zones.length ? zones.join(", ") : "any zone";
  return side === "vessel" ? `${size} vessels open in ${where}` : `${size} cargoes loading in ${where}`;
}

export function coversVessel(w: Watch, v: VesselView): boolean {
  if (w.side !== "vessel") return false;
  if (w.key) return w.key === vesselKey(v);
  const seg = vesselSegment(v.dwt_k);
  return (!w.segments.length || (seg != null && w.segments.includes(seg))) && (!w.zones.length || w.zones.includes(v.zone));
}

export function coversCargo(w: Watch, c: CargoView): boolean {
  if (w.side !== "cargo") return false;
  if (w.key) return w.key === cargoKey(c);
  const segs = cargoSegments(c);
  return (!w.segments.length || segs.some((s) => w.segments.includes(s))) && (!w.zones.length || w.zones.includes(c.zone));
}

/** The same vessel–cargo pair whichever email it came from. */
export const pairKey = (m: Match) => `${cargoKey(m.cargo)}§${vesselKey(m.vessel)}`;

// ── State, kept in this browser ─────────────────────────────────────────

export type Saved = {
  watches: Watch[];
  showMin: number;
  alertAll: boolean; // alerts for everything tracked (unless set for each one)
  alertMin: number; // ...at this level or better
  customAlerts: boolean; // alerts set for each tracked vessel, cargo or group instead
  desktop: boolean; // desktop notifications (the browser must allow them too)
  firstSeen: Record<string, number>; // pair key -> when it was first matched (negative: already there when tracking began, never "new")
  baselined: string[]; // watches whose matches at the time they were added were taken as seen
  lastViewed: number; // when the Matches tab was last looked at: later matches are "new"
  v?: number; // 2: Best fit became what's shown to start with
};

const KEEP_SEEN = 30 * 864e5;
export const empty = (): Saved => ({
  watches: [], showMin: SHOW_MIN, alertAll: true, alertMin: DEFAULT_MIN, customAlerts: false, desktop: true, firstSeen: {}, baselined: [], lastViewed: Date.now(), v: 2,
});

/** Whether a watch alerts, and from what level: its own setting, or the one for everything tracked. */
export const alertOf = (s: Pick<Saved, "alertAll" | "alertMin" | "customAlerts">, w: Watch) =>
  s.customAlerts ? { on: w.alerts, min: w.alertMin } : { on: s.alertAll, min: s.alertMin };

function load(accountId: string): Saved {
  try {
    const saved = JSON.parse(localStorage.getItem(`mailai.tracking.${accountId}`) || "{}");
    if (!saved.v) Object.assign(saved, { showMin: SHOW_MIN, v: 2 }); // saved before Best fit was the start
    saved.customAlerts = false; // alerts are one setting for everything now
    return { ...empty(), ...saved };
  } catch {
    return empty();
  }
}

/**
 * Note the matches found now (changes `s`). Returns the new ones worth an alert: a pair not matched before, covered by a
 * watch with alerts on, scoring at least that watch's level. Matches already there when a watch is added aren't new.
 */
export function recordMatches(s: Saved, matches: Match[], now = Date.now()): { alerts: Match[]; changed: boolean } {
  const alerts: Match[] = [];
  const baseline = new Set(s.watches.filter((w) => !s.baselined.includes(w.id)).map((w) => w.id));
  let changed = baseline.size > 0;
  for (const m of matches) {
    const k = pairKey(m);
    if (s.firstSeen[k]) continue;
    s.firstSeen[k] = now;
    changed = true;
    const by = s.watches.filter((w) => coversVessel(w, m.vessel) || coversCargo(w, m.cargo));
    if (by.length && by.every((w) => baseline.has(w.id))) s.firstSeen[k] = -now; // there before: not new
    else if (by.some((w) => !baseline.has(w.id) && alertOf(s, w).on && m.score >= alertOf(s, w).min)) alerts.push(m);
  }
  s.baselined = [...s.baselined, ...baseline];
  // Forget pairs not matched for a month (no longer in the list and first seen over 30 days ago).
  const current = new Set(matches.map(pairKey));
  for (const [k, t] of Object.entries(s.firstSeen))
    if (!current.has(k) && now - Math.abs(t) > KEEP_SEEN) (delete s.firstSeen[k], (changed = true));
  return { alerts, changed };
}

export type Tracking = ReturnType<typeof useTracking>;

export function useTracking(accountId: string) {
  const ref = useRef<Saved>(load(accountId));
  const [, setTick] = useState(0);
  const save = useCallback(() => {
    localStorage.setItem(`mailai.tracking.${accountId}`, JSON.stringify(ref.current));
    setTick((t) => t + 1);
  }, [accountId]);
  useEffect(() => {
    ref.current = load(accountId);
    setTick((t) => t + 1);
  }, [accountId]);

  const s = ref.current;
  const add = (ws: Omit<Watch, "id" | "created" | "alerts" | "alertMin">[]) => {
    const fresh = ws
      .filter((w) => !w.key || !s.watches.some((x) => x.side === w.side && x.key === w.key))
      .map((w): Watch => ({ ...w, id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`, created: Date.now(), alerts: s.alertAll, alertMin: s.alertMin }));
    if (!fresh.length) return;
    s.watches = [...s.watches, ...fresh];
    save();
  };
  const remove = (id: string) => ((s.watches = s.watches.filter((w) => w.id !== id)), (s.baselined = s.baselined.filter((b) => b !== id)), save());
  /**
   * The group for one side (by size and zone), changed as chips are tapped: one per side, none when nothing is chosen.
   * Each change is a new watch, so what it newly covers is taken as seen rather than alerted on.
   */
  const setGroup = (side: Watch["side"], segments: string[], zones: string[]) => {
    const old = s.watches.filter((w) => w.side === side && !w.key).map((w) => w.id);
    s.watches = s.watches.filter((w) => !old.includes(w.id));
    s.baselined = s.baselined.filter((b) => !old.includes(b));
    if (segments.length || zones.length) {
      const prev = s.watches.length;
      add([{ side, label: describeGroup(side, segments, zones), segments, zones }]);
      if (s.watches.length > prev) return;
    }
    save();
  };
  const update = (id: string, patch: Partial<Watch>) => ((s.watches = s.watches.map((w) => (w.id === id ? { ...w, ...patch } : w))), save());

  const record = (matches: Match[]): Match[] => {
    const { alerts, changed } = recordMatches(s, matches);
    if (changed) save();
    return alerts;
  };

  return {
    watches: s.watches,
    showMin: s.showMin,
    lastViewed: s.lastViewed,
    setShowMin: (n: number) => ((s.showMin = n), save()),
    alertAll: s.alertAll,
    alertMin: s.alertMin,
    customAlerts: s.customAlerts,
    desktop: s.desktop,
    setAlertAll: (on: boolean) => ((s.alertAll = on), save()),
    setAlertMin: (n: number) => ((s.alertMin = n), save()),
    setDesktop: (on: boolean) => ((s.desktop = on), save()),
    /** Set alerts for each one: each starts from the setting for everything. Back to one setting: theirs are dropped. */
    setCustomAlerts: (on: boolean) => {
      if (on && !s.customAlerts) s.watches = s.watches.map((w) => ({ ...w, alerts: s.alertAll, alertMin: s.alertMin }));
      s.customAlerts = on;
      save();
    },
    markViewed: () => ((s.lastViewed = Date.now()), save()),
    isNew: (m: Match) => (s.firstSeen[pairKey(m)] ?? 0) > s.lastViewed,
    add,
    remove,
    setGroup,
    groupFor: (side: Watch["side"]) => s.watches.find((w) => w.side === side && !w.key),
    update,
    record,
    /** Is this pair worth matching: is one side tracked? */
    covers: (v: VesselView, c: CargoView) => s.watches.some((w) => coversVessel(w, v) || coversCargo(w, c)),
    tracksVessel: (v: VesselView) => s.watches.some((w) => w.key && w.side === "vessel" && w.key === vesselKey(v)),
    tracksCargo: (c: CargoView) => s.watches.some((w) => w.key && w.side === "cargo" && w.key === cargoKey(c)),
    watchFor: (side: Watch["side"], key: string) => s.watches.find((w) => w.side === side && w.key === key),
  };
}

// ── Alerts ──────────────────────────────────────────────────────────────

export const canNotify = () => typeof Notification !== "undefined";

/** Desktop alert for new matches (one per match, or one summary for several). Clicking it brings the page back. */
export function notify(ms: Match[], onClick: () => void) {
  if (!canNotify() || Notification.permission !== "granted" || !ms.length) return;
  const line = (m: Match) => `${m.vessel.name} for ${[m.cargo.cargo ?? (m.cargo.kind === "time_charter" ? "TC" : "cargo"), m.cargo.load_location].filter(Boolean).join(" ex ")}`;
  const show = (title: string, body: string, tag: string) => {
    const n = new Notification(title, { body, tag, icon: `${import.meta.env.BASE_URL}favicon.svg` });
    n.onclick = () => (window.focus(), onClick(), n.close());
  };
  if (ms.length <= 3) for (const m of ms) show(`New match: ${suitability(m.score).label}`, `${line(m)}. ${m.timing.text}.`, pairKey(m));
  else show(`${ms.length} new matches`, ms.slice(0, 3).map(line).join("\n") + `\n…and ${ms.length - 3} more`, "mailai-matches");
}
