/** The Matches tab: open vessels against cargo orders, grouped by cargo or by vessel, with why each pair fits. */
import { useState } from "react";
import { dwtWindow, type Check, type Match } from "./match";
import type { CargoView } from "./CargoTable";
import { fmtQty } from "./CargoTable";
import type { VesselView } from "./VesselTable";
import { UNKNOWN } from "./zones";
import { downloadXlsx, num, text, when, type Column } from "./xlsx";

const zone = (z: string) => (z && z !== UNKNOWN ? z : null);
const k = (n: number) => `${Math.round(n * 10) / 10}K`;

const verdictWord = { ok: "Fits", near: "Close", unknown: "Unknown", no: "No" } as const;
const fitCell = (c: Check) => text(`${verdictWord[c.verdict]}: ${c.text}`);
const zoneText = (z: string) => text(zone(z));

/** One row per vessel–cargo pair, in the order shown, with every check spelled out so it can be filtered in Excel. */
const COLUMNS: Column<Match>[] = [
  { header: "Cargo", width: 22, cell: (m) => text(m.cargo.cargo ?? (m.cargo.kind === "time_charter" ? "Time charter" : null)) },
  { header: "Type", width: 8, cell: (m) => text(m.cargo.kind === "time_charter" ? "TC" : "Voyage") },
  { header: "Qty", width: 10, cell: (m) => text(fmtQty(m.cargo)) },
  { header: "Tolerance", width: 12, cell: (m) => text(m.cargo.tolerance) },
  { header: "Load / delivery", width: 22, cell: (m) => text(m.cargo.load_location) },
  { header: "Load zone", width: 10, cell: (m) => zoneText(m.cargo.zone) },
  { header: "Discharge / redelivery", width: 22, cell: (m) => text(m.cargo.discharge_location) },
  { header: "Laycan", width: 14, cell: (m) => text(m.cargo.laycan) },
  { header: "Account", width: 16, cell: (m) => text(m.cargo.account) },
  { header: "Ship wanted", width: 24, cell: (m) => text(m.cargo.vessel) },
  { header: "Vessel", width: 22, cell: (m) => text(m.vessel.name) },
  { header: "DWT (K)", width: 9, cell: (m) => num(m.vessel.dwt_k) },
  { header: "Built", width: 7, cell: (m) => num(m.vessel.built) },
  { header: "Open", width: 18, cell: (m) => text(m.vessel.open_location) },
  { header: "Open zone", width: 10, cell: (m) => zoneText(m.vessel.zone) },
  { header: "Open date", width: 14, cell: (m) => text(m.vessel.open_date) },
  { header: "Size", width: 30, cell: (m) => fitCell(m.size) },
  { header: "Ballast", width: 30, cell: (m) => fitCell(m.ballast) },
  { header: "Ballast days (min)", width: 10, cell: (m) => num(m.ballastDays?.[0]) },
  { header: "Ballast days (max)", width: 10, cell: (m) => num(m.ballastDays?.[1]) },
  { header: "Timing", width: 36, cell: (m) => fitCell(m.timing) },
  { header: "Checks that fit", width: 9, cell: (m) => num([m.size, m.ballast, m.timing].filter((c) => c.verdict === "ok").length) },
  { header: "Cargo received", width: 17, cell: (m) => when(m.cargo.received) },
  { header: "Cargo from", width: 26, cell: (m) => text(m.cargo.from) },
  { header: "Cargo email", width: 40, cell: (m) => text(m.cargo.subject || "(no subject)") },
  { header: "Vessel received", width: 17, cell: (m) => when(m.vessel.received) },
  { header: "Vessel from", width: 26, cell: (m) => text(m.vessel.from) },
  { header: "Vessel email", width: 40, cell: (m) => text(m.vessel.subject || "(no subject)") },
];

function Fit({ check, label }: { check: Check; label: string }) {
  const mark = check.verdict === "ok" ? "✓" : check.verdict === "near" ? "~" : "?";
  return (
    <td>
      <span className={`fit ${check.verdict}`} title={`${label}: ${check.text}`}>
        <span aria-hidden="true">{mark}</span> {check.text}
      </span>
    </td>
  );
}

const cargoName = (c: CargoView) =>
  [c.kind === "time_charter" ? "TC" : null, c.cargo ?? (c.kind === "time_charter" ? "Time charter" : "Cargo"), fmtQty(c), c.tolerance].filter(Boolean).join(" ");
const Place = ({ name, z }: { name: string | null; z: string }) => (
  <>
    {name ?? "?"}
    {zone(z) && <span className="cc">{z}</span>}
  </>
);

/** The cargo you're finding vessels for. */
function CargoHead({ c, n }: { c: CargoView; n: number }) {
  const w = dwtWindow(c);
  const facts = [`Laycan ${c.laycan ?? "not given"}`, w ? `takes ${k(w[0])}–${k(w[1])} DWT` : c.vessel, c.account].filter(Boolean);
  return (
    <header>
      <h3>{cargoName(c)}</h3>
      <p>
        <Place name={c.load_location} z={c.zone} /> → {c.discharge_location ?? "?"}
        <span className="muted"> · {facts.join(" · ")}</span>
      </p>
      <span className="muted count">{n === 1 ? "1 vessel" : `${n} vessels`}</span>
    </header>
  );
}

/** The vessel you're finding cargoes for. */
function VesselHead({ v, n }: { v: VesselView; n: number }) {
  const size = [v.dwt_k != null && `${v.dwt_k}K DWT`, v.built && `built ${v.built}`].filter(Boolean).join(", ");
  return (
    <header>
      <h3>{v.name}</h3>
      <p>
        Open <Place name={v.open_location} z={v.zone} />
        <span className="muted"> · {[v.open_date ?? "date not given", size].filter(Boolean).join(" · ")}</span>
      </p>
      <span className="muted count">{n === 1 ? "1 cargo" : `${n} cargoes`}</span>
    </header>
  );
}

/** What the three checks do, folded away until asked for. */
function HowMatched() {
  return (
    <details className="how">
      <summary>How are matches found?</summary>
      <p>Every open vessel is checked against every cargo order on three things. Each is marked ✓ fits, ~ close or ? not known.</p>
      <dl>
        <dt>Size</dt>
        <dd>
          The vessel's DWT against the quantity and its tolerance: from the smallest cargo less the tolerance + 1.5K, to the largest plus
          the tolerance + 10K. 50,000 mt 10% more or less takes 46.5–65K DWT. Time charters are checked against the size wanted
          (Supramax, Panamax, max 80K DWT…).
        </dd>
        <dt>Ballast</dt>
        <dd>
          Roughly how long the vessel needs to sail from its open zone to the load or delivery zone: 0–4 days within a zone, more between
          zones (West Africa to Brazil about 10–14 days). Up to 10 days fits; longer is a long ballast. Strict limits by size: under
          70K DWT, more than 20 days is left out; 70K DWT and over, more than 35 days.
        </dd>
        <dt>Timing</dt>
        <dd>
          Open date plus ballast, against the laycan. Arriving within the laycan fits. Arriving early is close, as the owner can slow
          down or wait; up to 3 days late is close; any later is left out.
        </dd>
      </dl>
      <p>
        A pair is left out if the size, ballast or timing clearly doesn't work, or if more than one check can't be judged. The rest are listed
        best fit first, then shortest ballast. Zones and sailing times are approximate on purpose: it's better to show a few vessels too
        many than to miss a good one.
      </p>
    </details>
  );
}

export function MatchTable({ matches, day }: { matches: Match[]; day: string }) {
  const [by, setBy] = useState<"cargo" | "vessel">("cargo");

  if (!matches.length)
    return (
      <p className="muted tab-empty">
        No vessel fits any of these cargoes on size, ballast and timing yet. Matches show up here as more positions and orders come in.
      </p>
    );

  // Groups in order of their best match (matches are sorted best first).
  const groups = new Map<string, Match[]>();
  for (const m of matches) {
    const key = by === "cargo" ? m.cargo.key : m.vessel.key;
    groups.set(key, [...(groups.get(key) ?? []), m]);
  }

  return (
    <>
      <div className="results-bar">
        <div className="seg" role="group" aria-label="Group matches">
          <button className={by === "cargo" ? "on" : ""} aria-pressed={by === "cargo"} onClick={() => setBy("cargo")}>By cargo</button>
          <button className={by === "vessel" ? "on" : ""} aria-pressed={by === "vessel"} onClick={() => setBy("vessel")}>By vessel</button>
        </div>
        <button onClick={() => downloadXlsx([...groups.values()].flat(), COLUMNS, "Matches", `Mail AI matches ${day}.xlsx`)}>
          Export to Excel
        </button>
      </div>
      <HowMatched />
      {[...groups.values()].map((ms) => (
        <section className="match-group" key={by === "cargo" ? ms[0].cargo.key : ms[0].vessel.key}>
          {by === "cargo" ? <CargoHead c={ms[0].cargo} n={ms.length} /> : <VesselHead v={ms[0].vessel} n={ms.length} />}
          <div className="table-wrap">
            <table className="matches">
              <thead>
                {by === "cargo" ? (
                  <tr><th>Vessel</th><th className="num">DWT</th><th className="num">Built</th><th>Open</th><th>Open date</th><th>Size</th><th>Ballast</th><th>Timing</th></tr>
                ) : (
                  <tr><th>Cargo</th><th>Load → discharge</th><th>Laycan</th><th>Account</th><th>Size</th><th>Ballast</th><th>Timing</th></tr>
                )}
              </thead>
              <tbody>
                {ms.map((m) => (
                  <tr key={`${m.cargo.key}|${m.vessel.key}`}>
                    {by === "cargo" ? (
                      <>
                        <td className="strong">{m.vessel.name}</td>
                        <td className="num">{m.vessel.dwt_k != null ? `${m.vessel.dwt_k}K` : "–"}</td>
                        <td className="num">{m.vessel.built ?? "–"}</td>
                        <td><Place name={m.vessel.open_location} z={m.vessel.zone} /></td>
                        <td className="nowrap">{m.vessel.open_date ?? "–"}</td>
                      </>
                    ) : (
                      <>
                        <td className="strong">{cargoName(m.cargo)}</td>
                        <td><Place name={m.cargo.load_location} z={m.cargo.zone} /> → {m.cargo.discharge_location ?? "?"}</td>
                        <td className="nowrap">{m.cargo.laycan ?? "–"}</td>
                        <td className="clip narrow">{m.cargo.account ?? "–"}</td>
                      </>
                    )}
                    <Fit check={m.size} label="Size" />
                    <Fit check={m.ballast} label="Ballast" />
                    <Fit check={m.timing} label="Timing" />
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      ))}
    </>
  );
}
