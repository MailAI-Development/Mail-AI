import { Fragment, useMemo, useState } from "react";
import { fmtK } from "./num";
import type { Cargo } from "./extract";
import type { StoredEmail } from "./store";
import { openDateKey, shortLaycan } from "./dates";
import { downloadXlsx, emailColumns, num, text, type Column } from "./xlsx";
import {
  collapse, emailCell, firstPlace, fromCell, groupSightings, PinButton, receivedCell, Sightings, useColumnOrder, useTable, ZoneCell, zoneOf,
  type BaseRow, type Col, type ZoneProps,
} from "./table";

type Row = Cargo & BaseRow & { dischargeZone: string; laycanKey: number | null; terms: string | null };
export type CargoView = Row & { earlier: Row[] };
type View = CargoView;

const isTC = (c: Cargo) => c.kind === "time_charter";

/** "30K", "30–32K", or null. */
export const fmtQty = (c: Cargo) =>
  c.qty_max_k == null ? null : c.qty_min_k != null && fmtK(c.qty_min_k) !== fmtK(c.qty_max_k) ? `${fmtK(c.qty_min_k)}–${fmtK(c.qty_max_k)}K` : `${fmtK(c.qty_max_k)}K`;

/**
 * The same order sent round by several brokers: same kind, commodity and route (first load and discharge place).
 * Time charters with no cargo named are told apart by charterer.
 */
export const cargoKey = (r: Cargo) =>
  [r.kind, collapse(r.cargo) || collapse(r.account), collapse(firstPlace(r.load_location)), collapse(firstPlace(r.discharge_location))].join("|");

const COLUMNS: Column<View>[] = [
  { header: "Type", width: 8, cell: (r) => text(isTC(r) ? "TC" : "Voyage") },
  { header: "Cargo", width: 22, cell: (r) => text(r.cargo) },
  { header: "Qty (K)", width: 9, cell: (r) => num(r.qty_max_k) },
  { header: "Qty", width: 12, cell: (r) => text([fmtQty(r), r.tolerance].filter(Boolean).join(" ")) },
  { header: "Load / delivery", width: 24, cell: (r) => text(r.load_location) },
  { header: "Load zone", width: 10, cell: (r) => text(r.zone) },
  { header: "Discharge / redelivery", width: 24, cell: (r) => text(r.discharge_location) },
  { header: "Discharge zone", width: 10, cell: (r) => text(r.dischargeZone) },
  { header: "Laycan", width: 14, cell: (r) => text(r.laycan) },
  { header: "Account", width: 18, cell: (r) => text(r.account) },
  { header: "Ship wanted", width: 26, cell: (r) => text(r.vessel) },
  { header: "Rates / duration", width: 24, cell: (r) => text(r.terms) },
  { header: "Commission", width: 14, cell: (r) => text(r.commission) },
  { header: "Notes", width: 30, cell: (r) => text(r.notes) },
  ...emailColumns<View>(),
];

/** One row per cargo order (latest sighting, with its zones), the same order from other emails in `earlier`. Also used for matching. */
export function cargoViews(emails: StoredEmail[], z: Pick<ZoneProps, "zonesReady" | "rowZones">): CargoView[] {
  const rows: Row[] = emails.flatMap((m) =>
    (m.cargoes ?? []).map((c, i) => {
      const key = `${m.id}:c${i}`;
      return {
        ...c, key, received: m.received, from: m.from, subject: m.subject, webLink: m.webLink,
        zone: z.zonesReady ? zoneOf(c.load_location, c.load_country, z.rowZones, `${key}:load`) : "",
        dischargeZone: z.zonesReady ? zoneOf(c.discharge_location, c.discharge_country, z.rowZones, `${key}:discharge`) : "",
        laycanKey: openDateKey(c.laycan, m.received),
        terms: isTC(c) ? c.duration : c.rates,
      };
    }),
  );
  // Brokers often leave the account out when they pass an order on: keep it from an earlier email of the same order.
  return groupSightings(rows, cargoKey).map((r) => (r.account ? r : { ...r, account: r.earlier.find((e) => e.account)?.account ?? null }));
}

/** One row per cargo order, with the same order from other emails under "×N". */
export function CargoTable({ emails, day, ...z }: { emails: StoredEmail[]; day: string } & ZoneProps) {
  const [editing, setEditing] = useState<string | null>(null);

  const views: View[] = useMemo(
    () => cargoViews(emails, z),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [emails, z.zonesReady, z.zoneVersion, z.rowZones], // zoneVersion: recompute after an override
  );

  const t = useTable(
    views,
    (r) => [r.cargo, r.account, r.load_location, r.discharge_location, r.zone, r.dischargeZone, r.laycan, r.vessel, r.terms,
            r.notes, r.from, r.subject, isTC(r) ? "TC time charter" : "voyage", fmtQty(r)],
    "received",
    { storageKey: `mailai.pins.cargoes.${z.accountId}`, keyOf: cargoKey },
  );

  const zone = (r: Row, which: "load" | "discharge") => (
    <ZoneCell
      zone={which === "load" ? r.zone : r.dischargeZone} place={which === "load" ? r.load_location : r.discharge_location}
      slot={`${r.key}:${which}`} editing={editing} setEditing={setEditing} {...z}
    />
  );

  // Every column after the cargo can be dragged into a different order.
  const plain = (id: string, label: string) => (d: object) => <th key={id} {...d}>{label}</th>;
  const cols: Col<Row>[] = [
    { id: "qty", head: (d) => t.th("Qty", "qty_max_k", true, d), cell: (r) => <td className="num nowrap" title={r.tolerance ?? undefined}>{fmtQty(r) ?? "–"}</td> },
    { id: "load", head: (d) => t.th("Load / delivery", "load_location", false, d), cell: (r) => <td className="place">{r.load_location ?? "–"}</td> },
    { id: "loadZone", head: (d) => t.th("Zone", "zone", false, d), cell: (r) => <td>{zone(r, "load")}</td> },
    { id: "discharge", head: (d) => t.th("Discharge / redelivery", "discharge_location", false, d), cell: (r) => <td className="place">{r.discharge_location ?? "–"}</td> },
    { id: "dischargeZone", head: (d) => t.th("Zone", "dischargeZone", false, d), cell: (r) => <td>{zone(r, "discharge")}</td> },
    { id: "laycan", head: (d) => t.th("Laycan", "laycanKey", false, d), cell: (r) => <td className="nowrap laycan" title={r.laycan ?? undefined}>{shortLaycan(r.laycan) ?? "–"}</td> },
    { id: "account", head: (d) => t.th("Account", "account", false, d), cell: (r) => <td className="clip narrow">{r.account ?? "–"}</td> },
    { id: "vessel", head: plain("vessel", "Ship wanted"), cell: (r) => <td className="clip" title={r.vessel ?? undefined}>{r.vessel ?? "–"}</td> },
    { id: "terms", head: plain("terms", "Rates / duration"), cell: (r) => <td className="clip narrow" title={r.terms ?? undefined}>{r.terms ?? "–"}</td> },
    { id: "comm", head: plain("comm", "Comm"), cell: (r) => <td className="nowrap muted">{r.commission ?? "–"}</td> },
    { id: "received", head: (d) => t.th("Received", "received", false, d), cell: receivedCell },
    { id: "from", head: (d) => t.th("From", "from", false, d), cell: fromCell },
    { id: "email", head: plain("email", "Email"), cell: emailCell },
  ];
  const c = useColumnOrder("mailai.columns.cargoes", cols);

  const row = (r: Row, sub: View | null) => (
    <tr key={r.key} {...t.rowProps(r, [!!sub && "sighting", z.fresh.has(r.key) && "fresh", !sub && t.isPinned(r as View) && "pinned"])}>
      <td className={sub ? "muted" : "strong"} title={r.notes ?? undefined}>
        <span className="lead">
          {!sub && <PinButton pinned={t.isPinned(r as View)} onToggle={() => t.togglePin(r as View)} />}
          {sub ? "Earlier" : <>{isTC(r) && <span className="kind" title="Time charter">TC</span>}{r.cargo ?? (isTC(r) ? "Time charter" : "–")}</>}
          {!sub && <Sightings count={(r as View).earlier.length + 1} open={t.open.has(r.key)} onToggle={() => t.toggleOpen(r.key)} />}
        </span>
      </td>
      {c.ordered.map((col) => <Fragment key={col.id}>{col.cell(r, !!sub)}</Fragment>)}
    </tr>
  );

  if (!views.length) return <p className="muted tab-empty">No cargo orders saved yet.</p>;

  return (
    <>
      <div className="results-bar">
        <input className="filter" placeholder="Search for a cargo, account, port…" value={t.filter} onChange={(e) => t.setFilter(e.target.value)} />
        <span className="muted small">{t.shown.length === views.length ? `${views.length} orders` : `${t.shown.length} of ${views.length}`}</span>
        {c.custom && <button className="link small" onClick={c.reset}>Reset columns</button>}
        <button onClick={() => downloadXlsx(t.shown, COLUMNS, "Cargoes", `Mail AI cargoes ${day}.xlsx`)} disabled={!t.shown.length}>
          Export to Excel
        </button>
      </div>
      {z.zonesReady && t.chips("Filter by load zone")}
      <div className="table-wrap">
        <table className="cargo">
          <thead>
            <tr>
              {t.th("Cargo", "cargo")}
              {c.ordered.map((col) => col.head(c.dragProps(col.id)))}
            </tr>
          </thead>
          <tbody>{t.shown.map((r) => [row(r, null), ...(t.open.has(r.key) ? r.earlier.map((e) => row(e, r)) : [])])}</tbody>
        </table>
      </div>
    </>
  );
}
