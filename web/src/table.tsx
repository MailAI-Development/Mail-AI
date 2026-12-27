/** Pieces shared by the Vessels and Cargoes tables: search, sort, zone chips, zone cells and sightings. */
import { useEffect, useMemo, useState, type DragEvent, type ReactNode } from "react";
import { setOverride, UNKNOWN, zoneCodes, zoneFor } from "./zones";
import { useKept } from "./kept";

/** What every row has, whichever table it's in. */
export type BaseRow = { key: string; received: string; from: string; subject: string; webLink: string; zone: string };
type Sort<T> = { col: keyof T & string; dir: 1 | -1 };

export const fmtReceived = (iso: string) =>
  new Date(iso).toLocaleString(undefined, { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" });

/** Letters and digits only, for matching names across emails ("SEA-STAR" = "SEASTAR"). */
export const collapse = (s: string | null | undefined) => (s ?? "").toUpperCase().replace(/[^A-Z0-9]/g, "");

/** The first of several places ("RIZHAO / QINGDAO / NINGBO" -> "RIZHAO"): what a zone is looked up and remembered by. */
export const firstPlace = (s: string | null) => s?.split(/\s*\/\s*/)[0]?.trim() || null;

/** Zone of a place, or a zone set by hand on a row with no place (rowZones, keyed by `${row key}:${which}`). */
export function zoneOf(place: string | null, country: string | null | undefined, rowZones: Record<string, string>, slot: string) {
  const p = firstPlace(place);
  return p ? zoneFor(p, country) : rowZones[slot] ?? UNKNOWN;
}

/** Group rows that are the same thing seen in several emails: newest first, the rest as `earlier`. */
export function groupSightings<T extends BaseRow>(rows: T[], keyOf: (r: T) => string): (T & { earlier: T[] })[] {
  const groups = new Map<string, T[]>();
  for (const r of rows) {
    const k = keyOf(r);
    groups.set(k, [...(groups.get(k) ?? []), r]);
  }
  return [...groups.values()].map((g) => {
    const [now, ...earlier] = g.sort((a, b) => b.received.localeCompare(a.received));
    return { ...now, earlier };
  });
}

/** Search box text, sort column and zone chips over a list of rows. */
/** Pinned rows, saved in this browser under `storageKey` by `keyOf` (the vessel or order, not one email's row). */
type Pins<T> = { storageKey: string; keyOf: (r: T) => string };

const loadPins = (storageKey: string) => {
  try {
    return new Set<string>(JSON.parse(localStorage.getItem(storageKey) || "[]"));
  } catch {
    return new Set<string>();
  }
};

export function useTable<T extends BaseRow>(rows: T[], searchable: (r: T) => unknown[], firstSort: keyof T & string, pins: Pins<T>) {
  // Kept while switching tabs, per table and account.
  const [filter, setFilter] = useKept(`${pins.storageKey}:filter`, "");
  const [sort, setSort] = useKept<Sort<T>>(`${pins.storageKey}:sort`, { col: firstSort, dir: -1 });
  const [zoneFilter, setZoneFilter] = useKept<Set<string>>(`${pins.storageKey}:zones`, () => new Set());
  const [open, setOpen] = useState<Set<string>>(new Set()); // rows whose earlier sightings are shown
  const [selected, setSelected] = useState<string | null>(null); // the row you're on
  const [pinned, setPinned] = useState(() => loadPins(pins.storageKey));
  useEffect(() => setPinned(loadPins(pins.storageKey)), [pins.storageKey]);
  const isPinned = (r: T) => pinned.has(pins.keyOf(r));
  const togglePin = (r: T) =>
    setPinned((cur) => {
      const next = new Set(cur);
      const k = pins.keyOf(r);
      if (!next.delete(k)) next.add(k);
      localStorage.setItem(pins.storageKey, JSON.stringify([...next]));
      return next;
    });

  const zoneCounts = useMemo(() => {
    const c = new Map<string, number>();
    for (const r of rows) c.set(r.zone, (c.get(r.zone) ?? 0) + 1);
    return [...c].sort((a, b) => b[1] - a[1]);
  }, [rows]);

  const shown = useMemo(() => {
    const q = filter.trim().toUpperCase();
    const blank = (v: unknown) => v == null || v === "" || v === UNKNOWN;
    const { col, dir } = sort;
    return rows
      .filter(
        (r) =>
          (zoneFilter.size === 0 || zoneFilter.has(r.zone)) &&
          (!q || searchable(r).some((v) => v != null && v !== false && String(v).toUpperCase().includes(q))),
      )
      .sort((a, b) => {
        const pa = isPinned(a), pb = isPinned(b);
        if (pa !== pb) return pa ? -1 : 1; // pinned rows first, then the chosen sort
        const x = a[col], y = b[col];
        if (blank(x) || blank(y)) return blank(x) === blank(y) ? 0 : blank(x) ? 1 : -1; // blanks always last
        const c = typeof x === "number" && typeof y === "number" ? x - y : String(x).localeCompare(String(y));
        return c * dir || b.received.localeCompare(a.received) || a.key.localeCompare(b.key);
      });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [rows, filter, zoneFilter, sort, pinned]);

  const toggle = (set: (f: (s: Set<string>) => Set<string>) => void, v: string) =>
    set((cur) => {
      const next = new Set(cur);
      if (!next.delete(v)) next.add(v);
      return next;
    });

  const th = (label: string, col: keyof T & string, num = false, extra: object = {}) => (
    <th key={col} {...extra} className={num ? "num" : undefined} aria-sort={sort.col === col ? (sort.dir === 1 ? "ascending" : "descending") : "none"}>
      <button
        className="sort"
        onClick={() => setSort((s) => ({ col, dir: s.col === col ? (s.dir === 1 ? -1 : 1) : col === "received" ? -1 : 1 }))}
      >
        {label}
        <span className="arrow">{sort.col === col ? (sort.dir === 1 ? "▲" : "▼") : ""}</span>
      </button>
    </th>
  );

  const chips = (label: string) =>
    zoneCounts.length > 1 && (
      <div className="chips" role="group" aria-label={label}>
        {zoneCounts.map(([z, n]) => (
          <button key={z} className={zoneFilter.has(z) ? "chip on" : "chip"} aria-pressed={zoneFilter.has(z)} onClick={() => toggle(setZoneFilter, z)}>
            {z === UNKNOWN ? "No zone" : z} <span>{n}</span>
          </button>
        ))}
        {zoneFilter.size > 0 && <button className="link" onClick={() => setZoneFilter(new Set())}>Clear</button>}
      </div>
    );

  const rowProps = (r: BaseRow, cls: (string | false)[]) => ({
    "aria-selected": selected === r.key,
    className: cls.filter(Boolean).join(" ") || undefined,
    onClick: (e: React.MouseEvent) => (e.target as HTMLElement).closest("a,button,select") || setSelected(r.key),
  });

  return { filter, setFilter, shown, th, chips, open, toggleOpen: (k: string) => toggle(setOpen, k), rowProps, isPinned, togglePin };
}

/** Pin a row to the top of its table; pinned rows carry the signal edge. */
export function PinButton({ pinned, onToggle }: { pinned: boolean; onToggle: () => void }) {
  return (
    <button className={pinned ? "pin on" : "pin"} aria-pressed={pinned} onClick={onToggle} title={pinned ? "Unpin" : "Pin to the top"}>
      <svg width="14" height="14" viewBox="0 0 24 24" fill={pinned ? "currentColor" : "none"} stroke="currentColor" strokeWidth="1.75" strokeLinejoin="round" strokeLinecap="round" aria-hidden="true">
        <path d="M9 3h6l-1 6 4 4H6l4-4-1-6Z" />
        <path d="M12 13v8" />
      </svg>
    </button>
  );
}

/** "×3": opens a row's earlier sightings underneath. */
export function Sightings({ count, open, onToggle }: { count: number; open: boolean; onToggle: () => void }) {
  if (count < 2) return null;
  return (
    <button
      className={open ? "sightings on" : "sightings"} aria-expanded={open} onClick={onToggle}
      title={`In ${count} emails. ${open ? "Hide" : "Show"} the earlier ones`}
    >
      ×{count}
    </button>
  );
}

/**
 * A zone you can click to change. With a place, the choice is remembered for that place (every row there follows,
 * now and in later scans); without one it's kept for this visit on this row only.
 */
export function ZoneCell(props: {
  zone: string; place: string | null; slot: string; zonesReady: boolean; editing: string | null;
  setEditing: (s: string | null) => void; onPortZone: () => void; setRowZones: (f: (z: Record<string, string>) => Record<string, string>) => void;
}) {
  const { zone, slot, zonesReady, editing, setEditing } = props;
  const place = firstPlace(props.place);
  if (editing === slot) {
    return (
      <select
        autoFocus value={zone === UNKNOWN ? "" : zone}
        onChange={(e) => {
          const z = e.target.value || null;
          if (place) {
            setOverride(place, z);
            props.onPortZone();
          } else {
            props.setRowZones(({ [slot]: _, ...rest }) => (z ? { ...rest, [slot]: z } : rest));
          }
          setEditing(null);
        }}
        onBlur={() => setEditing(null)}
      >
        <option value="">{place ? "Automatic" : "No zone"}</option>
        {zoneCodes().map((z) => <option key={z} value={z}>{z}</option>)}
      </select>
    );
  }
  return (
    <button
      className={zone === UNKNOWN ? "zone unknown" : "zone"} disabled={!zonesReady} onClick={() => setEditing(slot)}
      title={place ? `Change zone for ${place}` : "Set a zone for this row"}
    >
      {zone === UNKNOWN ? "Set zone" : zone || "…"}
    </button>
  );
}

/** Received, From and Email: columns both tables have. */
export const receivedCell = (r: BaseRow) => <td className="muted nowrap">{fmtReceived(r.received)}</td>;
export const fromCell = (r: BaseRow) => <td className="muted clip">{r.from}</td>;
export const emailCell = (r: BaseRow) => (
  <td className="clip">
    {r.webLink ? <a href={r.webLink} target="_blank" rel="noreferrer">{r.subject || "(no subject)"}</a> : r.subject || "(no subject)"}
  </td>
);

/** A movable column: its header (given the drag props to spread on its <th>) and its cell for a row. */
export type Col<R> = { id: string; head: (drag: object) => ReactNode; cell: (r: R, sub: boolean) => ReactNode };

/**
 * Column order the person chose by dragging headers, saved in this browser under `storageKey`.
 * Columns added in a later version (not in the saved order) go at the end.
 */
export function useColumnOrder<R>(storageKey: string, cols: Col<R>[]) {
  const ids = cols.map((c) => c.id);
  const [saved, setSaved] = useState<string[] | null>(() => {
    try {
      return JSON.parse(localStorage.getItem(storageKey) || "null");
    } catch {
      return null;
    }
  });
  const [dragging, setDragging] = useState<string | null>(null);
  const [over, setOver] = useState<string | null>(null);

  const order = saved ? [...saved.filter((id) => ids.includes(id)), ...ids.filter((id) => !saved.includes(id))] : ids;
  const ordered = order.map((id) => cols.find((c) => c.id === id)!);

  const move = (from: string, to: string) => {
    const next = order.filter((id) => id !== from);
    next.splice(order.indexOf(to), 0, from); // dragged right: lands after the target; left: before it
    setSaved(next);
    localStorage.setItem(storageKey, JSON.stringify(next));
  };
  const reset = () => {
    setSaved(null);
    localStorage.removeItem(storageKey);
  };
  const end = () => (setDragging(null), setOver(null));

  const dragProps = (id: string) => ({
    draggable: true,
    title: "Drag to move this column",
    "data-dragging": dragging === id || undefined,
    "data-drop": over === id && dragging ? (order.indexOf(dragging) < order.indexOf(id) ? "after" : "before") : undefined,
    onDragStart: (e: DragEvent) => {
      setDragging(id);
      e.dataTransfer.effectAllowed = "move";
      e.dataTransfer.setData("text/plain", id); // Firefox won't start a drag without data
    },
    onDragOver: (e: DragEvent) => {
      if (!dragging || dragging === id) return;
      e.preventDefault();
      setOver(id);
    },
    onDragLeave: () => setOver((o) => (o === id ? null : o)),
    onDrop: (e: DragEvent) => {
      e.preventDefault();
      if (dragging && dragging !== id) move(dragging, id);
      end();
    },
    onDragEnd: end,
  });

  return { ordered, dragProps, reset, custom: order.join() !== ids.join() };
}

/** What both tables need from the workspace for zones. */
export type ZoneProps = {
  zonesReady: boolean;
  zoneVersion: number;
  onPortZone: () => void;
  rowZones: Record<string, string>;
  setRowZones: (f: (z: Record<string, string>) => Record<string, string>) => void;
  fresh: Set<string>;
  accountId: string; // pins are saved per Microsoft account
};
