/** The Vessels / Cargoes tabs over the saved emails, shared by the signed-in workspace and drag-in mode. */
import { useEffect, useMemo, useState, type ReactNode } from "react";
import type { StoredEmail } from "./store";
import type { ZoneProps } from "./table";
import { VesselTable } from "./VesselTable";
import { CargoTable } from "./CargoTable";

const day = (d: Date) => d.toISOString().slice(0, 10);

export function useCounts(emails: StoredEmail[]) {
  return useMemo(
    () => ({
      vessels: emails.reduce((n, e) => n + e.vessels.length, 0),
      cargoes: emails.reduce((n, e) => n + (e.cargoes?.length ?? 0), 0),
    }),
    [emails],
  );
}

export function Results({ emails, zoneProps, footer }: { emails: StoredEmail[]; zoneProps: ZoneProps; footer: ReactNode }) {
  const [tab, setTab] = useState<"vessels" | "cargoes">("vessels");
  const counts = useCounts(emails);
  if (counts.vessels + counts.cargoes === 0) return null;
  return (
    <section className="results">
      <div className="tabs" role="tablist">
        {(["vessels", "cargoes"] as const).map((t) => (
          <button key={t} role="tab" aria-selected={tab === t} className={tab === t ? "tab on" : "tab"} onClick={() => setTab(t)}>
            {t === "vessels" ? "Vessels" : "Cargoes"} <span>{counts[t].toLocaleString()}</span>
          </button>
        ))}
      </div>
      {tab === "vessels" ? <VesselTable emails={emails} day={day(new Date())} {...zoneProps} /> : <CargoTable emails={emails} day={day(new Date())} {...zoneProps} />}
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
