/**
 * The Matches tab. Brokers choose what to track (vessels or cargoes, one by one or as a group by segment and zone);
 * Mail AI keeps matching those as emails come in, shows the matches (filtered by how good they are, searchable),
 * and alerts on new ones.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { dwtWindow, MAX_SCORE, suitability, type Check, type Match } from "./match";
import type { CargoView } from "./CargoTable";
import { cargoKey, fmtQty } from "./CargoTable";
import { fmtK } from "./num";
import type { VesselView } from "./VesselTable";
import { vesselKey } from "./VesselTable";
import { UNKNOWN, zoneCodes } from "./zones";
import { dateWindow } from "./dates";
import { useKept } from "./kept";
import { downloadXlsx, num, text, when, type Column } from "./xlsx";
import {
  canNotify, cargoSegments, coversCargo, coversVessel, describeGroup, LEVELS, SEGMENTS, sideKey, vesselSegment,
  type Tracking, type Watch,
} from "./tracking";

const zone = (z: string) => (z && z !== UNKNOWN ? z : null);
const k = (n: number) => `${fmtK(n)}K`;
const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString()} ${n === 1 ? one : many}`;
const has = (q: string, ...vals: unknown[]) => !q || vals.some((v) => v != null && v !== false && String(v).toUpperCase().includes(q));

const verdictWord = { ok: "Fits", near: "Close", unknown: "Unknown", no: "No" } as const;
const fitCell = (c: Check) => text(`${verdictWord[c.verdict]}: ${c.text}`);
const zoneText = (z: string) => text(zone(z));

type Ranked = Match & { rank: number };

/** One row per vessel–cargo pair, in the order shown, with every check spelled out so it can be filtered in Excel. */
const COLUMNS: Column<Ranked>[] = [
  { header: "Rank", width: 6, cell: (m) => num(m.rank) },
  { header: "Suitability", width: 11, cell: (m) => text(suitability(m.score).label) },
  { header: `Score (of ${MAX_SCORE})`, width: 9, cell: (m) => num(m.score) },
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

/** Rank in its list and how suitable it is: "1  Best fit ●●●●●●". */
function Suitability({ m, rank }: { m: Match; rank: number }) {
  const s = suitability(m.score);
  return (
    <>
      <td className="num rank">{rank}</td>
      <td className="nowrap">
        <span className={`suit ${s.tier}`} title={`Score ${m.score} of ${MAX_SCORE}: 2 for each check that fits, 1 for each that's close`}>
          {s.label}
          <span className="meter" aria-hidden="true">
            {Array.from({ length: MAX_SCORE }, (_, i) => <i key={i} className={i < m.score ? "on" : ""} />)}
          </span>
        </span>
      </td>
    </>
  );
}

const cargoName = (c: CargoView) =>
  [c.kind === "time_charter" ? "TC" : null, c.cargo ?? (c.kind === "time_charter" ? "Time charter" : "Cargo"), fmtQty(c), c.tolerance].filter(Boolean).join(" ");
const vesselName = (v: VesselView) => [v.name, v.dwt_k != null && `${fmtK(v.dwt_k)}K`].filter(Boolean).join(" ");
const Place = ({ name, z }: { name: string | null; z: string }) => (
  <>
    {name ?? "?"}
    {zone(z) && <span className="cc">{z}</span>}
  </>
);
const NewTag = () => <span className="new-tag">New</span>;

/** The cargo you're finding vessels for. */
function CargoHead({ c, n, hidden }: { c: CargoView; n: number; hidden: number }) {
  const w = dwtWindow(c);
  const facts = [`Laycan ${c.laycan ?? "not given"}`, w ? `takes ${k(w[0])}–${k(w[1])} DWT` : c.vessel, c.account].filter(Boolean);
  return (
    <header>
      <h3>{cargoName(c)}</h3>
      <p>
        <Place name={c.load_location} z={c.zone} /> → {c.discharge_location ?? "?"}
        <span className="muted"> · {facts.join(" · ")}</span>
      </p>
      <span className="muted count">{plural(n, "vessel")}{hidden > 0 && `, ${hidden} weaker hidden`}</span>
    </header>
  );
}

/** The vessel you're finding cargoes for. */
function VesselHead({ v, n, hidden }: { v: VesselView; n: number; hidden: number }) {
  const size = [v.dwt_k != null && `${fmtK(v.dwt_k)}K DWT`, v.built && `built ${v.built}`].filter(Boolean).join(", ");
  return (
    <header>
      <h3>{v.name}</h3>
      <p>
        Open <Place name={v.open_location} z={v.zone} />
        <span className="muted"> · {[v.open_date ?? "date not given", size].filter(Boolean).join(" · ")}</span>
      </p>
      <span className="muted count">{plural(n, "cargo", "cargoes")}{hidden > 0 && `, ${hidden} weaker hidden`}</span>
    </header>
  );
}

/** What the checks do, folded away until asked for. */
function HowMatched({ bottom = false }: { bottom?: boolean }) {
  return (
    <details className={bottom ? "how bottom" : "how"}>
      <summary>How are matches found?</summary>
      <p>
        Each vessel or cargo you track is checked against every cargo or vessel in your emails, again each time new emails come in.
        Each check is marked ✓ fits, ~ close or ? not known.
      </p>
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
        <dt>Ranking</dt>
        <dd>
          Each match scores 2 for every check that fits and 1 for every check that's close, out of 6: Best fit (6), Strong (5), Good (4),
          Possible (3 or less). Matches are ranked by score, then by the shortest ballast.
        </dd>
      </dl>
      <p>
        A pair is left out if the size, ballast or timing clearly doesn't work, or if more than one check can't be judged. Zones and
        sailing times are approximate on purpose: it's better to show a few vessels too many than to miss a good one.
      </p>
    </details>
  );
}

// ── Choosing what to track ──────────────────────────────────────────────

function Chips({ all, on, toggle, label }: { all: string[]; on: string[]; toggle: (v: string) => void; label: string }) {
  return (
    <div className="chips" role="group" aria-label={label}>
      {all.map((v) => (
        <button key={v} className={on.includes(v) ? "chip on" : "chip"} aria-pressed={on.includes(v)} onClick={() => toggle(v)}>{v}</button>
      ))}
    </div>
  );
}

const flip = (list: string[], v: string) => (list.includes(v) ? list.filter((x) => x !== v) : [...list, v]);

const nouns = (side: Watch["side"]) => (side === "vessel" ? (["vessel", "vessels"] as const) : (["cargo", "cargoes"] as const));

/**
 * Choosing what to match, all in one place: a group by size and zone first (applied as soon as a chip is tapped),
 * then picking cargoes or vessels one by one.
 */
function TrackPicker({ vessels, cargoes, tracking, side }: { vessels: VesselView[]; cargoes: CargoView[]; tracking: Tracking; side: Watch["side"] }) {
  const [query, setQuery] = useKept(`matches:pick:${side}`, "");
  const [pickOpen, setPickOpen] = useKept("matches:pickOpen", false);
  const picked = tracking.watches.filter((w) => w.side === side && w.key).length;
  const q = query.trim().toUpperCase();
  const [one, many] = nouns(side);
  const group = tracking.groupFor(side);
  const segments = group?.segments ?? [];
  const zones = group?.zones ?? [];

  const items = useMemo(() => {
    if (side === "vessel")
      return vessels
        .filter((v) => has(q, v.name, v.open_location, v.zone, v.open_date, v.from, v.subject, vesselSegment(v.dwt_k), v.dwt_k != null && `${fmtK(v.dwt_k)}K`))
        .map((v) => ({ key: vesselKey(v), label: vesselName(v), detail: [v.open_location, zone(v.zone), v.open_date, vesselSegment(v.dwt_k)].filter(Boolean).join(" · "), from: v.from }));
    return cargoes
      .filter((c) => has(q, c.cargo, c.account, c.load_location, c.discharge_location, c.zone, c.laycan, c.vessel, c.from, c.subject, ...cargoSegments(c)))
      .map((c) => ({ key: cargoKey(c), label: cargoName(c), detail: [`${c.load_location ?? "?"} → ${c.discharge_location ?? "?"}`, zone(c.zone), c.laycan, c.account].filter(Boolean).join(" · "), from: c.from }));
  }, [side, q, vessels, cargoes]);
  // A–Z by name, so a vessel or cargo is easy to find.
  const sorted = useMemo(() => [...items].sort((a, b) => a.label.localeCompare(b.label, undefined, { numeric: true }) || a.detail.localeCompare(b.detail)), [items]);
  const shown = sorted.slice(0, 200);
  const untracked = items.filter((i) => !tracking.watchFor(side, i.key));
  const track = (is: typeof items) => tracking.add(is.map((i) => ({ side, key: i.key, label: i.label, segments: [], zones: [] })));
  const untrack = (is: typeof items) => is.forEach((i) => { const w = tracking.watchFor(side, i.key); if (w) tracking.remove(w.id); });

  const groupCount = group
    ? side === "vessel" ? vessels.filter((v) => coversVessel(group, v)).length : cargoes.filter((c) => coversCargo(group, c)).length
    : 0;

  return (
    <div className="track-picker">
      <section className="pick-group">
        <h4>
          By size and zone
          {group && <button className="link" onClick={() => tracking.setGroup(side, [], [])}>Clear filters</button>}
        </h4>
        <div className="chip-row">
          <span className="chip-label">Size</span>
          <Chips all={SEGMENTS.map(([n]) => n)} on={segments} toggle={(v) => tracking.setGroup(side, flip(segments, v), zones)} label="Sizes" />
        </div>
        <div className="chip-row">
          <span className="chip-label">{side === "vessel" ? "Open zone" : "Load zone"}</span>
          <Chips all={zoneCodes()} on={zones} toggle={(v) => tracking.setGroup(side, segments, flip(zones, v))} label="Zones" />
        </div>
        <p className="small group-now">
          {group ? (
            <><b>Matching {describeGroup(side, segments, zones)}</b> <span className="muted">· {plural(groupCount, one, many)} now</span></>
          ) : (
            <span className="muted">Tap a size or a zone (or both) and the matches appear below.</span>
          )}
        </p>
      </section>

      {/* Folded away to start with: most start from a size and zone. Opening or closing it is kept while switching tabs. */}
      <details className="pick-one" open={pickOpen} onToggle={(e) => setPickOpen((e.currentTarget as HTMLDetailsElement).open)}>
        <summary>
          Or pick {many} one by one
          {picked > 0 && <span className="muted"> · {picked.toLocaleString()} picked</span>}
        </summary>
        <div className="results-bar">
          <input className="filter" placeholder={side === "vessel" ? "Search vessels: name, port, zone, size, sender…" : "Search cargoes: cargo, port, zone, charterer, sender…"}
            value={query} onChange={(e) => setQuery(e.target.value)} aria-label={`Search ${many}`} />
          <span className="muted small">{plural(items.length, one, many)}</span>
        </div>
        <ul className="pick-list">
          {items.length > 0 && (
            <li className="select-all">
              <label>
                <input type="checkbox" checked={!untracked.length} ref={(el) => { if (el) el.indeterminate = untracked.length > 0 && untracked.length < items.length; }}
                  onChange={() => (untracked.length ? track(untracked) : untrack(items))} />
                <b>Select all</b> <span className="muted">{q ? `${plural(items.length, "result")} for this search` : `all ${plural(items.length, one, many)}`}</span>
              </label>
            </li>
          )}
          {shown.map((i) => (
            <li key={i.key}>
              <label className="clip">
                <input type="checkbox" checked={!!tracking.watchFor(side, i.key)} onChange={(e) => (e.target.checked ? track([i]) : untrack([i]))} />
                <b>{i.label}</b> <span className="muted">{i.detail}</span>
              </label>
            </li>
          ))}
          {items.length > shown.length && <li className="muted small">…{items.length - shown.length} more: search to narrow down</li>}
          {!items.length && <li className="muted small">Nothing found.</li>}
        </ul>
      </details>
    </div>
  );
}

/** What's tracked, with each one's alert level. */
function WatchList({ tracking, counts }: { tracking: Tracking; counts: Map<string, number> }) {
  return (
    <ul className="watch-list">
      {tracking.watches.map((w) => (
        <li key={w.id}>
          <span className="clip">
            <span className="kind">{w.side === "vessel" ? (w.key ? "Vessel" : "Vessels") : w.key ? "Cargo" : "Cargoes"}</span> <b>{w.label}</b>{" "}
            <span className="muted">· {plural(counts.get(w.id) ?? 0, "match", "matches")}</span>
          </span>
          {tracking.customAlerts && (
            <>
              <label className="small">
                <input type="checkbox" checked={w.alerts} onChange={(e) => tracking.update(w.id, { alerts: e.target.checked })} /> Alert
              </label>
              <select className={w.alerts ? "small" : "small hidden"} value={w.alertMin} disabled={!w.alerts}
                onChange={(e) => tracking.update(w.id, { alertMin: Number(e.target.value) })} aria-label={`Alert level for ${w.label}`}>
                {LEVELS.map(([n, label]) => <option key={n} value={n}>{label}</option>)}
              </select>
            </>
          )}
          <button className="link" onClick={() => tracking.remove(w.id)}>Stop</button>
        </li>
      ))}
    </ul>
  );
}

/** One alert setting for everything tracked, or (ticked) one for each. */
function AlertSettings({ tracking }: { tracking: Tracking }) {
  return (
    <div className="alert-settings small">
      {/* Hidden rather than removed when alerts are chosen for each, so nothing beside it moves. */}
      <span className={tracking.customAlerts ? "hidden" : undefined}>
        <>
          <label>
            <input type="checkbox" checked={tracking.alertAll} onChange={(e) => tracking.setAlertAll(e.target.checked)} /> Alert me to new matches
          </label>
          <select value={tracking.alertMin} onChange={(e) => tracking.setAlertMin(Number(e.target.value))} aria-label="Alert level"
            className={tracking.alertAll ? undefined : "hidden"} disabled={!tracking.alertAll}>
            {LEVELS.map(([n, label]) => <option key={n} value={n}>{label}</option>)}
          </select>
        </>
      </span>
      <label className="custom">
        <input type="checkbox" checked={tracking.customAlerts} onChange={(e) => tracking.setCustomAlerts(e.target.checked)} /> Choose alerts for each
      </label>
    </div>
  );
}

/** Desktop notifications, on top of the "New" tags: on or off here, and allowed by the browser. They come while Mail AI is open in a tab. */
function DesktopAlerts({ tracking }: { tracking: Tracking }) {
  const [perm, setPerm] = useState(canNotify() ? Notification.permission : "unsupported");
  if (perm === "unsupported") return <span className="muted small">This browser can't show desktop alerts.</span>;
  if (perm === "denied") return <span className="muted small">Desktop alerts are blocked for this site in your browser settings.</span>;
  if (perm === "granted" && tracking.desktop)
    return (
      <span className="muted small" title="Alerts come while Mail AI is open in a tab">
        Desktop alerts on <button className="link" onClick={() => tracking.setDesktop(false)}>Turn off</button>
      </span>
    );
  return (
    <button className="link small" onClick={() => (perm === "granted" ? tracking.setDesktop(true) : Notification.requestPermission().then((p) => (setPerm(p), p === "granted" && tracking.setDesktop(true))))}>
      Turn on desktop alerts
    </button>
  );
}

// ── The tab ─────────────────────────────────────────────────────────────

type Group = { key: string; side: Watch["side"]; item: VesselView | CargoView; all: Match[]; shown: Match[] };

// Column widths (px; null shares what's left): rank, suitability, then the other side's details, then size, ballast, timing.
const CARGO_COLS = [44, 150, 160, 60, 60, 170, 100, null, null, null];
const VESSEL_COLS = [44, 150, 200, 210, 96, 120, null, null, null];

const TIER: Record<number, string> = { 6: "Best fit", 5: "Strong", 4: "Good" };

const PAGE = 10; // tracked cargoes or vessels shown at a time, in each section
const TOP = 3; // matches shown for each before "Show all"

export function MatchTable({ vessels, cargoes, matches, tracking, day }: {
  vessels: VesselView[]; cargoes: CargoView[]; matches: Match[]; tracking: Tracking; day: string;
}) {
  const [query, setQuery] = useKept("matches:query", "");
  const [side, setSide] = useKept<Watch["side"]>("matches:side", "cargo");
  // Which results are shown: a tab each. Follows the choice above when that changes, and can be switched on its own.
  const [view, setView] = useKept<Watch["side"]>("matches:view", "cargo");
  const [pages, setPages] = useState({ cargo: 1, vessel: 1 });
  const [order, setOrder] = useKept<"soonest" | "best" | "name">("matches:order", "soonest");
  // Leaving the tab: matches seen so far are no longer "new".
  const markViewed = useRef(tracking.markViewed);
  markViewed.current = tracking.markViewed;
  useEffect(() => () => markViewed.current(), []);

  const q = query.trim().toUpperCase();
  const matchHas = (m: Match) =>
    has(q, m.vessel.name, m.vessel.open_location, m.vessel.zone, m.vessel.from, m.cargo.cargo, m.cargo.account, m.cargo.load_location,
      m.cargo.discharge_location, m.cargo.zone, m.cargo.from, suitability(m.score).label);

  // Groups: each tracked cargo with its vessels, each tracked vessel with its cargoes (best match first).
  const { groups, perWatch } = useMemo(() => {
    const byKey = new Map<string, Group>();
    const perWatch = new Map<string, number>();
    const cargoWatches = tracking.watches.filter((w) => w.side === "cargo");
    const vesselWatches = tracking.watches.filter((w) => w.side === "vessel");
    const add = (side: Watch["side"], item: VesselView | CargoView, m: Match) => {
      const key = `${side}:${sideKey(side, item)}`;
      const g = byKey.get(key) ?? { key, side, item, all: [], shown: [] };
      g.all.push(m);
      byKey.set(key, g);
    };
    for (const m of matches) {
      const cw = cargoWatches.filter((w) => coversCargo(w, m.cargo));
      const vw = vesselWatches.filter((w) => coversVessel(w, m.vessel));
      if (cw.length) add("cargo", m.cargo, m);
      if (vw.length) add("vessel", m.vessel, m);
      for (const w of [...cw, ...vw]) if (m.score >= tracking.showMin) perWatch.set(w.id, (perWatch.get(w.id) ?? 0) + 1);
    }
    for (const g of byKey.values()) g.shown = g.all.filter((m) => m.score >= tracking.showMin);
    return { groups: [...byKey.values()], perWatch };
  }, [matches, tracking.watches, tracking.showMin]);

  const visible = groups
    .map((g) => ({ ...g, shown: g.shown.filter(matchHas) }))
    .filter((g) => g.shown.length);
  const best = (g: Group) => g.shown[0]?.score ?? 0;
  const name = (g: Group) => (g.side === "vessel" ? (g.item as VesselView).name : cargoName(g.item as CargoView)) ?? "";
  // When it's needed: a cargo's laycan, a vessel's open date. Dates already gone by come after the rest, then no date.
  const now = Date.now();
  const when = (g: Group) => {
    const w = g.side === "vessel" ? dateWindow((g.item as VesselView).open_date, g.item.received) : dateWindow((g.item as CargoView).laycan, g.item.received);
    return !w ? 3e15 : w[1] < now - 864e5 ? 2e15 + w[0] : w[0];
  };
  const byName = (a: Group, b: Group) => name(a).localeCompare(name(b));
  const sorts = {
    soonest: (a: Group, b: Group) => when(a) - when(b) || best(b) - best(a) || byName(a, b),
    best: (a: Group, b: Group) => best(b) - best(a) || b.shown.length - a.shown.length || when(a) - when(b) || byName(a, b),
    name: byName,
  };
  const ordered = (side: Watch["side"]) => visible.filter((g) => g.side === side).sort(sorts[order]);
  const cargoGroups = ordered("cargo");
  const vesselGroups = ordered("vessel");

  const panel = (
    <section className="tracking">
      <header>
        <h3>Choose what to match</h3>
        <div className="seg" role="group" aria-label="What to find">
          {(["cargo", "vessel"] as const).map((s) => (
            <button key={s} className={side === s ? "on" : ""} aria-pressed={side === s} onClick={() => (setSide(s), setView(s))}>
              {s === "cargo" ? "Vessels for my cargoes" : "Cargoes for my vessels"}
            </button>
          ))}
        </div>
        <DesktopAlerts tracking={tracking} />
      </header>
      <TrackPicker vessels={vessels} cargoes={cargoes} tracking={tracking} side={side} />
      {tracking.watches.length > 0 && (
        <footer>
          <AlertSettings tracking={tracking} />
          {tracking.customAlerts && <WatchList tracking={tracking} counts={perWatch} />}
        </footer>
      )}
    </section>
  );
  if (!tracking.watches.length)
    return (
      <>
        {panel}
        <HowMatched />
      </>
    );

  const exportRows = (view === "cargo" ? cargoGroups : vesselGroups).flatMap((g) => g.shown.map((m, i) => ({ ...m, rank: i + 1 })));
  const level = LEVELS.find(([n]) => n === tracking.showMin)?.[1].toLowerCase() ?? "this level";
  // Tracked cargoes or vessels left out by the Show level: they have matches, just none this good.
  const weaker = (s: Watch["side"]) => groups.filter((g) => g.side === s && g.all.length && !g.shown.length);
  const section = (s: Watch["side"], list: Group[]) => {
    const hidden = q ? [] : weaker(s);
    if (!list.length && !hidden.length)
      return (
        <p className="muted tab-empty">
          {q ? "No matches for that search." : !tracking.watches.some((w) => w.side === s)
            ? `Nothing chosen here yet: choose ${s === "cargo" ? "Vessels for my cargoes" : "Cargoes for my vessels"} above.`
            : `No matches shown at ${level} yet. Try showing more under Show.`}
        </p>
      );
    const n = pages[s] * PAGE;
    const [one, many] = nouns(s);
    // The level that would bring them in: the best of their best matches.
    const top = Math.max(...hidden.map((g) => Math.max(...g.all.map((m) => m.score))));
    const reveal = hidden.length ? LEVELS.find(([lv]) => lv <= top) : undefined;
    return (
      <>
        {hidden.length > 0 && reveal && (
          <p className="notice hidden-by-level small">
            <span>
              <b>{plural(hidden.length, `more ${one}`, `more ${many}`)} not shown:</b>{" "}
              {hidden.length === 1 ? "its" : "their"} matches are all weaker than {TIER[tracking.showMin] ?? "this"}.
              Change <b>Show</b> above to see {hidden.length === 1 ? "it" : "them"}.
            </span>
            <button className="link" onClick={() => tracking.setShowMin(reveal[0])}>Show {reveal[1].toLowerCase()}</button>
          </p>
        )}
        {list.slice(0, n).map((g) => <MatchGroup key={g.key} g={g} tracking={tracking} />)}
        {list.length > n && (
          <button className="more" onClick={() => setPages((p) => ({ ...p, [s]: p[s] + 1 }))}>
            Show {Math.min(PAGE, list.length - n)} more <span className="muted">of {(list.length - n).toLocaleString()} left</span>
          </button>
        )}
      </>
    );
  };

  return (
    <>
      {panel}

      <div className="tabs inner match-tabs" role="tablist" aria-label="Matches">
        {(["cargo", "vessel"] as const).map((t) => {
          const list = t === "cargo" ? cargoGroups : vesselGroups;
          return (
            <button key={t} role="tab" aria-selected={view === t} className={view === t ? "tab on" : "tab"} onClick={() => setView(t)}>
              {t === "cargo" ? "Vessels for your cargoes" : "Cargoes for your vessels"} <span>{list.length.toLocaleString()}</span>
            </button>
          );
        })}
      </div>
      <div className="results-bar matches-bar">
        <input className="filter" placeholder="Search matches: vessel, cargo, port, zone, charterer…" value={query} onChange={(e) => setQuery(e.target.value)} aria-label="Search matches" />
        <label className="small">
          Order{" "}
          <select value={order} onChange={(e) => setOrder(e.target.value as typeof order)}>
            <option value="soonest">{view === "cargo" ? "Soonest laycan first" : "Opening soonest first"}</option>
            <option value="best">Best match first</option>
            <option value="name">A–Z</option>
          </select>
        </label>
        <label className="small">
          Show{" "}
          <select value={tracking.showMin} onChange={(e) => tracking.setShowMin(Number(e.target.value))}>
            {LEVELS.map(([n, label]) => <option key={n} value={n}>{label}</option>)}
          </select>
        </label>
        <button onClick={() => downloadXlsx(exportRows, COLUMNS, "Matches", `Mail AI matches ${day}.xlsx`)} disabled={!exportRows.length}>
          Export to Excel
        </button>
      </div>
      {section(view, view === "cargo" ? cargoGroups : vesselGroups)}

      <HowMatched bottom />
    </>
  );
}

function MatchGroup({ g, tracking }: { g: Group; tracking: Tracking }) {
  const [all, setAll] = useState(false);
  const rows = all ? g.shown : g.shown.slice(0, TOP);
  const hidden = g.all.length - g.all.filter((m) => m.score >= tracking.showMin).length;
  const forCargo = g.side === "cargo";
  return (
    <section className="match-group">
      {forCargo ? <CargoHead c={g.item as CargoView} n={g.shown.length} hidden={hidden} /> : <VesselHead v={g.item as VesselView} n={g.shown.length} hidden={hidden} />}
      {g.shown.length === 0 ? (
        <p className="muted small">No matches at this level yet.</p>
      ) : (
        <div className="table-wrap">
          <table className={forCargo ? "matches for-cargo" : "matches for-vessel"}>
            {/* Fixed widths, the same in every table, so long text can't stretch a column across the page. */}
            <colgroup>
              {(forCargo ? CARGO_COLS : VESSEL_COLS).map((w, i) => <col key={i} style={w ? { width: w } : undefined} />)}
            </colgroup>
            <thead>
              {forCargo ? (
                <tr><th className="num" title="Rank">#</th><th>Suitability</th><th>Vessel</th><th className="num">DWT</th><th className="num">Built</th><th>Open</th><th>Open date</th><th>Size</th><th>Ballast</th><th>Timing</th></tr>
              ) : (
                <tr><th className="num" title="Rank">#</th><th>Suitability</th><th>Cargo</th><th>Load → discharge</th><th>Laycan</th><th>Account</th><th>Size</th><th>Ballast</th><th>Timing</th></tr>
              )}
            </thead>
            <tbody>
              {rows.map((m, i) => (
                <tr key={`${m.cargo.key}|${m.vessel.key}`} className={i === 0 ? "top" : undefined}>
                  <Suitability m={m} rank={i + 1} />
                  {forCargo ? (
                    <>
                      <td className="strong nowrap cut" title={m.vessel.name}>{m.vessel.name}{tracking.isNew(m) && <NewTag />}</td>
                      <td className="num">{m.vessel.dwt_k != null ? `${fmtK(m.vessel.dwt_k)}K` : "–"}</td>
                      <td className="num">{m.vessel.built ?? "–"}</td>
                      <td className="cut" title={m.vessel.open_location ?? undefined}><Place name={m.vessel.open_location} z={m.vessel.zone} /></td>
                      <td className="cut" title={m.vessel.open_date ?? undefined}>{m.vessel.open_date ?? "–"}</td>
                    </>
                  ) : (
                    <>
                      <td className="strong nowrap cut" title={cargoName(m.cargo)}>{cargoName(m.cargo)}{tracking.isNew(m) && <NewTag />}</td>
                      <td className="cut" title={`${m.cargo.load_location ?? "?"} → ${m.cargo.discharge_location ?? "?"}`}><Place name={m.cargo.load_location} z={m.cargo.zone} /> → {m.cargo.discharge_location ?? "?"}</td>
                      <td className="cut" title={m.cargo.laycan ?? undefined}>{m.cargo.laycan ?? "–"}</td>
                      <td className="cut" title={m.cargo.account ?? undefined}>{m.cargo.account ?? "–"}</td>
                    </>
                  )}
                  <Fit check={m.size} label="Size" />
                  <Fit check={m.ballast} label="Ballast" />
                  <Fit check={m.timing} label="Timing" />
                </tr>
              ))}
            </tbody>
          </table>
          {g.shown.length > TOP && (
            <button className="link small show-all" onClick={() => setAll((a) => !a)} aria-expanded={all}>
              {all ? "Hide" : "Show all"}
            </button>
          )}
        </div>
      )}
    </section>
  );
}
