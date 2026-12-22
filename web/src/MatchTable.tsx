/** The Matches tab: open vessels against cargo orders, grouped by cargo or by vessel, with why each pair fits. */
import { Fragment, useState } from "react";
import type { Check, Match } from "./match";
import type { CargoView } from "./CargoTable";
import { fmtQty } from "./CargoTable";
import type { VesselView } from "./VesselTable";
import { UNKNOWN } from "./zones";
import { downloadXlsx, num, text, when, type Column } from "./xlsx";

const zone = (z: string) => (z && z !== UNKNOWN ? z : null);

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

const verdictWord = { ok: "Fits", near: "Close", unknown: "Unknown", no: "No" } as const;
const fitCell = (c: Check) => text(`${verdictWord[c.verdict]}: ${c.text}`);
const zoneText = (z: string) => text(zone(z));

/** One row per vessel–cargo pair, in the order shown, with every check spelled out so it can be filtered in Excel. */
const COLUMNS: Column<Match>[] = [
  { header: "Cargo", width: 22, cell: (m) => text(m.cargo.cargo ?? (m.cargo.kind === "time_charter" ? "Time charter" : null)) },
  { header: "Type", width: 8, cell: (m) => text(m.cargo.kind === "time_charter" ? "TC" : "Voyage") },
  { header: "Qty", width: 10, cell: (m) => text(fmtQty(m.cargo)) },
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
  { header: "Date", width: 30, cell: (m) => fitCell(m.date) },
  { header: "Area", width: 24, cell: (m) => fitCell(m.area) },
  { header: "Checks that fit", width: 9, cell: (m) => num([m.size, m.date, m.area].filter((c) => c.verdict === "ok").length) },
  { header: "Cargo received", width: 17, cell: (m) => when(m.cargo.received) },
  { header: "Cargo from", width: 26, cell: (m) => text(m.cargo.from) },
  { header: "Cargo email", width: 40, cell: (m) => text(m.cargo.subject || "(no subject)") },
  { header: "Vessel received", width: 17, cell: (m) => when(m.vessel.received) },
  { header: "Vessel from", width: 26, cell: (m) => text(m.vessel.from) },
  { header: "Vessel email", width: 40, cell: (m) => text(m.vessel.subject || "(no subject)") },
];

const cargoName = (c: CargoView) => [c.kind === "time_charter" ? "TC" : null, c.cargo ?? (c.kind === "time_charter" ? "Time charter" : "Cargo"), fmtQty(c)].filter(Boolean).join(" ");
const route = (c: CargoView) => [c.load_location ?? "?", c.discharge_location ?? "?"].join(" → ");

function CargoHead({ c, n }: { c: CargoView; n: number }) {
  return (
    <>
      <b>{cargoName(c)}</b> <span>{route(c)}</span>
      {zone(c.zone) && <span className="cc">{c.zone}</span>}
      <span className="muted"> · laycan {c.laycan ?? "not given"}{c.vessel ? ` · ${c.vessel}` : ""}{c.account ? ` · ${c.account}` : ""}</span>
      <span className="muted count">{n === 1 ? "1 vessel" : `${n} vessels`}</span>
    </>
  );
}

function VesselHead({ v, n }: { v: VesselView; n: number }) {
  return (
    <>
      <b>{v.name}</b> <span>{[v.dwt_k != null && `${v.dwt_k}K`, v.built].filter(Boolean).join(" · ")}</span>
      <span className="muted"> · open {v.open_location ?? "?"}</span>
      {zone(v.zone) && <span className="cc">{v.zone}</span>}
      <span className="muted"> {v.open_date ?? ""}</span>
      <span className="muted count">{n === 1 ? "1 cargo" : `${n} cargoes`}</span>
    </>
  );
}

export function MatchTable({ matches, day }: { matches: Match[]; day: string }) {
  const [by, setBy] = useState<"cargo" | "vessel">("cargo");

  if (!matches.length)
    return (
      <p className="muted tab-empty">
        No vessel fits any of these cargoes on size, date and area yet. Matches show up here as more positions and orders come in.
      </p>
    );

  // Groups in order of their best match (matches are sorted best first).
  const groups = new Map<string, Match[]>();
  for (const m of matches) {
    const k = by === "cargo" ? m.cargo.key : m.vessel.key;
    groups.set(k, [...(groups.get(k) ?? []), m]);
  }

  return (
    <>
      <div className="results-bar">
        <div className="seg" role="group" aria-label="Group matches">
          <button className={by === "cargo" ? "on" : ""} aria-pressed={by === "cargo"} onClick={() => setBy("cargo")}>By cargo</button>
          <button className={by === "vessel" ? "on" : ""} aria-pressed={by === "vessel"} onClick={() => setBy("vessel")}>By vessel</button>
        </div>
        <span className="muted small">
          Each open vessel checked against each order on size, date and area. Pairs that clearly don't fit are left out.
        </span>
        <button onClick={() => downloadXlsx([...groups.values()].flat(), COLUMNS, "Matches", `Mail AI matches ${day}.xlsx`)}>
          Export to Excel
        </button>
      </div>
      <div className="table-wrap">
        <table className="matches">
          <thead>
            <tr>
              <th>{by === "cargo" ? "Vessel" : "Cargo"}</th>
              <th>{by === "cargo" ? "Open" : "Load → discharge"}</th>
              <th>{by === "cargo" ? "Date" : "Laycan"}</th>
              <th>Size</th>
              <th>Date</th>
              <th>Area</th>
            </tr>
          </thead>
          <tbody>
            {[...groups.values()].map((ms) => (
              <Fragment key={by === "cargo" ? ms[0].cargo.key : ms[0].vessel.key}>
                <tr className="group">
                  <td colSpan={6}>{by === "cargo" ? <CargoHead c={ms[0].cargo} n={ms.length} /> : <VesselHead v={ms[0].vessel} n={ms.length} />}</td>
                </tr>
                {ms.map((m) => (
                  <tr key={`${m.cargo.key}|${m.vessel.key}`}>
                    {by === "cargo" ? (
                      <>
                        <td className="strong">
                          {m.vessel.name}
                          <span className="muted"> {[m.vessel.dwt_k != null && `${m.vessel.dwt_k}K`, m.vessel.built].filter(Boolean).join(" · ")}</span>
                        </td>
                        <td>
                          {m.vessel.open_location ?? "–"}
                          {zone(m.vessel.zone) && <span className="cc">{m.vessel.zone}</span>}
                        </td>
                        <td className="nowrap">{m.vessel.open_date ?? "–"}</td>
                      </>
                    ) : (
                      <>
                        <td className="strong">{cargoName(m.cargo)}{m.cargo.account && <span className="muted"> {m.cargo.account}</span>}</td>
                        <td>
                          {route(m.cargo)}
                          {zone(m.cargo.zone) && <span className="cc">{m.cargo.zone}</span>}
                        </td>
                        <td className="nowrap">{m.cargo.laycan ?? "–"}</td>
                      </>
                    )}
                    <Fit check={m.size} label="Size" />
                    <Fit check={m.date} label="Date" />
                    <Fit check={m.area} label="Area" />
                  </tr>
                ))}
              </Fragment>
            ))}
          </tbody>
        </table>
      </div>
    </>
  );
}
