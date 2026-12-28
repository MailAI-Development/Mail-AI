/** The Vessels / Cargoes / Matches tabs over the saved emails, shared by the signed-in workspace and drag-in mode. */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import type { StoredEmail } from "./store";
import type { ZoneProps } from "./table";
import { VesselTable, vesselKey, vesselViews } from "./VesselTable";
import { CargoTable, cargoKey, cargoViews } from "./CargoTable";
import { MatchTable } from "./MatchTable";
import { findMatches } from "./match";
import { notify, useTracking, type Tracking } from "./tracking";

const day = (d: Date) => d.toISOString().slice(0, 10);

/** Matching off (the live build): nothing tracked, nothing stored. */
const NO_TRACKING = {
  watches: [], showMin: 6, lastViewed: 0, setShowMin: () => {}, alertAll: false, alertMin: 5, customAlerts: false, desktop: false,
  setAlertAll: () => {}, setAlertMin: () => {}, setDesktop: () => {}, setCustomAlerts: () => {}, markViewed: () => {}, isNew: () => false, add: () => {}, remove: () => {}, setGroup: () => {}, groupFor: () => undefined,
  update: () => {}, record: () => [], covers: () => false, tracksVessel: () => false, tracksCargo: () => false, watchFor: () => undefined,
} as unknown as Tracking;

/** Matches is still being tested: on with `npm run dev` (or a build with VITE_MATCHES=1), left out of the live site (vite.config.ts). */
declare const __MATCHES__: boolean;

export function useCounts(emails: StoredEmail[]) {
  return useMemo(
    () => ({
      // The same vessel or order seen in several emails is one row in the table, so it counts once.
      vessels: new Set(emails.flatMap((e) => e.vessels.map(vesselKey))).size,
      cargoes: new Set(emails.flatMap((e) => (e.cargoes ?? []).map(cargoKey))).size,
    }),
    [emails],
  );
}

export function Results({ emails, zoneProps, footer }: { emails: StoredEmail[]; zoneProps: ZoneProps; footer: ReactNode }) {
  const [tab, setTab] = useState<"vessels" | "cargoes" | "matches">("matches");
  const counts = useCounts(emails);
  const { zonesReady, zoneVersion, rowZones } = zoneProps;
  // Matches: only for what's tracked, worked out again whenever emails come in, whichever tab is open.
  // __MATCHES__ is a build-time constant, so this is always the same hook (or none) for a build.
  // eslint-disable-next-line react-hooks/rules-of-hooks
  const tracking: Tracking = __MATCHES__ ? useTracking(zoneProps.accountId) : NO_TRACKING;
  const vessels = useMemo(
    () => (__MATCHES__ ? vesselViews(emails, zoneProps) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [emails, zonesReady, zoneVersion, rowZones], // zoneVersion: recompute after an override
  );
  const cargoes = useMemo(
    () => (__MATCHES__ ? cargoViews(emails, zoneProps) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [emails, zonesReady, zoneVersion, rowZones],
  );
  const matches = useMemo(
    () => (__MATCHES__ && zonesReady && tracking.watches.length ? findMatches(vessels, cargoes, tracking.covers) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [vessels, cargoes, zonesReady, tracking.watches],
  );
  // New matches worth an alert: a desktop notification (if allowed) that opens the Matches tab.
  useEffect(() => {
    if (!__MATCHES__ || !zonesReady) return;
    const fresh = tracking.record(matches);
    if (tracking.desktop) notify(fresh, () => setTab("matches"));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [matches, zonesReady]);
  const shownMatches = matches.filter((m) => m.score >= tracking.showMin);
  const newMatches = shownMatches.filter(tracking.isNew).length;
  if (counts.vessels + counts.cargoes === 0) return null;
  // Matches need both: until there are vessels and cargoes (or with matching off), the tab isn't shown.
  const tabs = __MATCHES__ && counts.vessels && counts.cargoes ? (["matches", "vessels", "cargoes"] as const) : (["vessels", "cargoes"] as const);
  const shown = tab === "matches" && tabs.length === 2 ? "vessels" : tab;
  const label = { vessels: "Vessels", cargoes: "Cargoes", matches: "Matches" };
  const count = { ...counts, matches: shownMatches.length };
  return (
    <section className="results">
      <div className="tabs" role="tablist">
        {tabs.map((t) => (
          <button key={t} role="tab" aria-selected={shown === t} className={shown === t ? "tab on" : "tab"} onClick={() => setTab(t)}>
            {label[t]} <span>{count[t].toLocaleString()}</span>
            {t === "matches" && newMatches > 0 && <b className="new-count">{newMatches} new</b>}
          </button>
        ))}
      </div>
      {shown === "vessels" ? (
        <VesselTable emails={emails} day={day(new Date())} {...zoneProps} />
      ) : shown === "cargoes" ? (
        <CargoTable emails={emails} day={day(new Date())} {...zoneProps} />
      ) : __MATCHES__ ? (
        <MatchTable vessels={vessels} cargoes={cargoes} matches={matches} tracking={tracking} day={day(new Date())} />
      ) : null}
      {footer}
    </section>
  );
}

/** "Clear saved data": takes two clicks, the first arms it for a few seconds. */
export function ClearButton({ onClear }: { onClear: () => void }) {
  const [armed, setArmed] = useState(false);
  useEffect(() => {
    if (!armed) return;
    const t = setTimeout(() => setArmed(false), 4000);
    return () => clearTimeout(t);
  }, [armed]);
  return (
    <button className={armed ? "link danger" : "link"} onClick={() => (armed ? (setArmed(false), onClear()) : setArmed(true))} onBlur={() => setArmed(false)}>
      {armed ? "Click again to delete all" : "Clear saved data"}
    </button>
  );
}
