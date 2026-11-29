import { useMemo, useState } from "react";
import type { Vessel } from "./extract";
import type { StoredEmail } from "./store";
import { openDateKey } from "./dates";
import { downloadXlsx, emailColumns, num, text, type Column } from "./xlsx";
import { collapse, emailCells, groupSightings, PinButton, Sightings, useTable, ZoneCell, zoneOf, type BaseRow, type ZoneProps } from "./table";

type Row = Vessel & BaseRow & { dateKey: number | null };
type View = Row & { earlier: Row[] };

/** Same vessel across emails: ignore case, an MV/M.V. prefix, spaces and punctuation. */
const vesselKey = (r: Row) => collapse(r.name.replace(/^\s*M\.?\s?V\.?\s+/i, ""));

const COLUMNS: Column<View>[] = [
  { header: "Vessel", width: 26, cell: (r) => text(r.name) },
  { header: "DWT (K)", width: 9, cell: (r) => num(r.dwt_k) },
  { header: "Built", width: 7, cell: (r) => num(r.built) },
  { header: "Open", width: 22, cell: (r) => text(r.open_location) },
  { header: "Country", width: 9, cell: (r) => text(r.open_country) },
  { header: "Zone", width: 10, cell: (r) => text(r.zone) },
  { header: "Open date", width: 14, cell: (r) => text(r.open_date) },
  ...emailColumns<View>(),
];

/** One row per vessel: its latest open position, with earlier sightings under "×N". */
export function VesselTable({ emails, day, ...z }: { emails: StoredEmail[]; day: string } & ZoneProps) {
  const [editing, setEditing] = useState<string | null>(null);

  const views: View[] = useMemo(() => {
    const rows: Row[] = emails.flatMap((m) =>
      m.vessels.map((v, i) => {
        const key = `${m.id}:${i}`;
        return {
          ...v, key, received: m.received, from: m.from, subject: m.subject, webLink: m.webLink,
          zone: z.zonesReady ? zoneOf(v.open_location, v.open_country, z.rowZones, `${key}:open`) : "",
          dateKey: openDateKey(v.open_date, m.received),
        };
      }),
    );
    return groupSightings(rows, vesselKey).map((v) => ({
      ...v,
      // Size and build year don't change, so fill them from any sighting.
      dwt_k: v.dwt_k ?? v.earlier.find((e) => e.dwt_k != null)?.dwt_k ?? null,
      built: v.built ?? v.earlier.find((e) => e.built != null)?.built ?? null,
    }));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [emails, z.zonesReady, z.zoneVersion, z.rowZones]); // zoneVersion: recompute after an override

  const t = useTable(
    views,
    (r) => [r.name, r.open_location, r.open_country, r.zone, r.open_date, r.from, r.subject, r.dwt_k != null && `${r.dwt_k}K`, r.built],
    "received",
    { storageKey: `mailai.pins.vessels.${z.accountId}`, keyOf: vesselKey },
  );

  const row = (r: Row, sub: View | null) => (
    <tr key={r.key} {...t.rowProps(r, [!!sub && "sighting", z.fresh.has(r.key) && "fresh", !sub && t.isPinned(r as View) && "pinned"])}>
      <td className={sub ? "muted" : "strong"}>
        <span className="lead">
          {!sub && <PinButton pinned={t.isPinned(r as View)} onToggle={() => t.togglePin(r as View)} />}
          {sub ? "Earlier" : r.name}
          {!sub && <Sightings count={(r as View).earlier.length + 1} open={t.open.has(r.key)} onToggle={() => t.toggleOpen(r.key)} />}
        </span>
      </td>
      <td className="num">{r.dwt_k != null ? `${r.dwt_k}K` : "–"}</td>
      <td className="num">{r.built ?? "–"}</td>
      <td>
        {r.open_location ?? "–"}
        {r.open_country && <span className="cc" title="Country">{r.open_country}</span>}
      </td>
      <td>
        <ZoneCell zone={r.zone} place={r.open_location} slot={`${r.key}:open`} editing={editing} setEditing={setEditing} {...z} />
      </td>
      <td className="nowrap">{r.open_date ?? "–"}</td>
      {emailCells(r)}
    </tr>
  );

  if (!views.length) return <p className="muted tab-empty">No vessel positions saved yet.</p>;

  return (
    <>
      <div className="results-bar">
        <input className="filter" placeholder="Search for a vessel, port, sender…" value={t.filter} onChange={(e) => t.setFilter(e.target.value)} />
        <span className="muted small">{t.shown.length === views.length ? `${views.length} vessels` : `${t.shown.length} of ${views.length}`}</span>
        <button onClick={() => downloadXlsx(t.shown, COLUMNS, "Positions", `Mail AI positions ${day}.xlsx`)} disabled={!t.shown.length}>
          Export to Excel
        </button>
      </div>
      {z.zonesReady && t.chips("Filter by zone")}
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              {t.th("Vessel", "name")}{t.th("DWT", "dwt_k", true)}{t.th("Built", "built", true)}{t.th("Open", "open_location")}
              {t.th("Zone", "zone")}{t.th("Date", "dateKey")}{t.th("Received", "received")}{t.th("From", "from")}<th>Email</th>
            </tr>
          </thead>
          <tbody>{t.shown.map((r) => [row(r, null), ...(t.open.has(r.key) ? r.earlier.map((e) => row(e, r)) : [])])}</tbody>
        </table>
      </div>
    </>
  );
}
