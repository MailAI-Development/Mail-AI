/** The Vessels / Cargoes / Matches tabs over the saved emails, shared by the signed-in workspace and drag-in mode. */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import type { StoredEmail } from "./store";
import type { ZoneProps } from "./table";
import { VesselTable, vesselKey, vesselViews } from "./VesselTable";
import { CargoTable, cargoKey, cargoViews } from "./CargoTable";
import { MatchTable } from "./MatchTable";
import { findMatches } from "./match";

const day = (d: Date) => d.toISOString().slice(0, 10);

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
  const [tab, setTab] = useState<"vessels" | "cargoes" | "matches">("vessels");
  const counts = useCounts(emails);
  const { zonesReady, zoneVersion, rowZones } = zoneProps;
  const matches = useMemo(
    () => (__MATCHES__ && zonesReady && counts.vessels && counts.cargoes ? findMatches(vesselViews(emails, zoneProps), cargoViews(emails, zoneProps)) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [emails, zonesReady, zoneVersion, rowZones, counts.vessels, counts.cargoes], // zoneVersion: recompute after an override
  );
  if (counts.vessels + counts.cargoes === 0) return null;
  // Matches need both: until there are vessels and cargoes (or with matching off), the tab isn't shown.
  const tabs = __MATCHES__ && counts.vessels && counts.cargoes ? (["vessels", "cargoes", "matches"] as const) : (["vessels", "cargoes"] as const);
  const shown = tab === "matches" && tabs.length === 2 ? "vessels" : tab;
  const label = { vessels: "Vessels", cargoes: "Cargoes", matches: "Matches" };
  const count = { ...counts, matches: matches.length };
  return (
    <section className="results">
      <div className="tabs" role="tablist">
        {tabs.map((t) => (
          <button key={t} role="tab" aria-selected={shown === t} className={shown === t ? "tab on" : "tab"} onClick={() => setTab(t)}>
            {label[t]} <span>{count[t].toLocaleString()}</span>
          </button>
        ))}
      </div>
      {shown === "vessels" ? (
        <VesselTable emails={emails} day={day(new Date())} {...zoneProps} />
      ) : shown === "cargoes" ? (
        <CargoTable emails={emails} day={day(new Date())} {...zoneProps} />
      ) : __MATCHES__ ? (
        <MatchTable matches={matches} day={day(new Date())} />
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
