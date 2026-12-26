/**
 * The Matches tab. Brokers choose what to track (vessels or cargoes, one by one or as a group by segment and zone);
 * Mail AI keeps matching those as emails come in, shows the matches (filtered by how good they are, searchable),
 * and alerts on new ones.
 */
import { useEffect, useMemo, useRef, useState } from "react";
import { dwtWindow, MAX_SCORE, suitability, type Check, type Match } from "./match";
import type { CargoView } from "./CargoTable";
import { cargoKey, fmtQty } from "./CargoTable";
import type { VesselView } from "./VesselTable";
import { vesselKey } from "./VesselTable";
import { UNKNOWN, zoneCodes } from "./zones";
import { downloadXlsx, num, text, when, type Column } from "./xlsx";
import {
  canNotify, cargoSegments, coversCargo, coversVessel, describeGroup, LEVELS, SEGMENTS, sideKey, vesselSegment,
  type Tracking, type Watch,
} from "./tracking";

const zone = (z: string) => (z && z !== UNKNOWN ? z : null);
const k = (n: number) => `${Math.round(n * 10) / 10}K`;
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
const vesselName = (v: VesselView) => [v.name, v.dwt_k != null && `${v.dwt_k}K`].filter(Boolean).join(" ");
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
  const size = [v.dwt_k != null && `${v.dwt_k}K DWT`, v.built && `built ${v.built}`].filter(Boolean).join(", ");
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
function HowMatched() {
  return (
    <details className="how">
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

/** Search your vessels or cargoes and track them one by one, or track a whole group by segment and zone. */
function TrackPicker({ vessels, cargoes, tracking }: { vessels: VesselView[]; cargoes: CargoView[]; tracking: Tracking }) {
  const [side, setSide] = useState<Watch["side"]>("cargo");
  const [mode, setMode] = useState<"pick" | "group">("pick");
  const [query, setQuery] = useState("");
  const [segments, setSegments] = useState<string[]>([]);
  const [zones, setZones] = useState<string[]>([]);
  const q = query.trim().toUpperCase();

  const items = useMemo(() => {
    if (side === "vessel")
      return vessels
        .filter((v) => has(q, v.name, v.open_location, v.zone, v.open_date, v.from, v.subject, vesselSegment(v.dwt_k), v.dwt_k != null && `${v.dwt_k}K`))
        .map((v) => ({ key: vesselKey(v), label: vesselName(v), detail: [v.open_location, zone(v.zone), v.open_date, vesselSegment(v.dwt_k)].filter(Boolean).join(" · "), from: v.from }));
    return cargoes
      .filter((c) => has(q, c.cargo, c.account, c.load_location, c.discharge_location, c.zone, c.laycan, c.vessel, c.from, c.subject, ...cargoSegments(c)))
      .map((c) => ({ key: cargoKey(c), label: cargoName(c), detail: [`${c.load_location ?? "?"} → ${c.discharge_location ?? "?"}`, zone(c.zone), c.laycan, c.account].filter(Boolean).join(" · "), from: c.from }));
  }, [side, q, vessels, cargoes]);
  const shown = items.slice(0, 50);
  const untracked = items.filter((i) => !tracking.watchFor(side, i.key));
  const track = (is: typeof items) => tracking.add(is.map((i) => ({ side, key: i.key, label: i.label, segments: [], zones: [] })));
  const untrack = (is: typeof items) => is.forEach((i) => { const w = tracking.watchFor(side, i.key); if (w) tracking.remove(w.id); });

  const groupCount =
    side === "vessel"
      ? vessels.filter((v) => coversVessel({ side, segments, zones } as Watch, v)).length
      : cargoes.filter((c) => coversCargo({ side, segments, zones } as Watch, c)).length;
  const knownZones = zoneCodes();

  return (
    <div className="track-picker">
      <p className="muted small">
        Choose the cargoes or vessels you want matches for. Mail AI keeps matching them as new emails come in, and alerts you to good new matches.
      </p>
      <div className="results-bar">
        <div className="seg" role="group" aria-label="Track vessels or cargoes">
          <button className={side === "cargo" ? "on" : ""} aria-pressed={side === "cargo"} onClick={() => setSide("cargo")}>Cargoes</button>
          <button className={side === "vessel" ? "on" : ""} aria-pressed={side === "vessel"} onClick={() => setSide("vessel")}>Vessels</button>
        </div>
        <div className="seg" role="group" aria-label="One by one or a group">
          <button className={mode === "pick" ? "on" : ""} aria-pressed={mode === "pick"} onClick={() => setMode("pick")}>One by one</button>
          <button className={mode === "group" ? "on" : ""} aria-pressed={mode === "group"} onClick={() => setMode("group")}>A group</button>
        </div>
      </div>

      {mode === "pick" ? (
        <>
          <div className="results-bar">
            <input className="filter" placeholder={side === "vessel" ? "Search vessels: name, port, zone, segment, sender…" : "Search cargoes: cargo, port, zone, charterer, sender…"}
              value={query} onChange={(e) => setQuery(e.target.value)} aria-label="Search" />
            <span className="muted small">{plural(items.length, side === "vessel" ? "vessel" : "cargo", side === "vessel" ? "vessels" : "cargoes")}</span>
          </div>
          <ul className="pick-list">
            {items.length > 0 && (
              <li className="select-all">
                <label>
                  <input type="checkbox" checked={!untracked.length} ref={(el) => { if (el) el.indeterminate = untracked.length > 0 && untracked.length < items.length; }}
                    onChange={() => (untracked.length ? track(untracked) : untrack(items))} />
                  <b>Select all</b>{" "}
                  <span className="muted">{q ? `${plural(items.length, "result")} for this search` : `all ${plural(items.length, side === "vessel" ? "vessel" : "cargo", side === "vessel" ? "vessels" : "cargoes")}`}</span>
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
        </>
      ) : (
        <div className="group-form">
          <p className="muted small">
            Track every {side === "vessel" ? "vessel" : "cargo"} in a segment or zone, including ones that arrive later. Leave a row empty for any.
          </p>
          <h4>Segment</h4>
          <Chips all={SEGMENTS.map(([s]) => s)} on={segments} toggle={(v) => setSegments((c) => flip(c, v))} label="Segments" />
          <h4>{side === "vessel" ? "Open zone" : "Load or delivery zone"}</h4>
          <Chips all={knownZones} on={zones} toggle={(v) => setZones((c) => flip(c, v))} label="Zones" />
          <div className="results-bar">
            <span><b>{describeGroup(side, segments, zones)}</b> <span className="muted">· {plural(groupCount, side === "vessel" ? "vessel" : "cargo", side === "vessel" ? "vessels" : "cargoes")} now</span></span>
            <button className="primary" onClick={() => (tracking.add([{ side, label: describeGroup(side, segments, zones), segments, zones }]), setSegments([]), setZones([]))}>
              Track this group
            </button>
          </div>
        </div>
      )}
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

export function MatchTable({ vessels, cargoes, matches, tracking, day }: {
  vessels: VesselView[]; cargoes: CargoView[]; matches: Match[]; tracking: Tracking; day: string;
}) {
  const [query, setQuery] = useState("");
  // One panel, two views in the same place: what's tracked, and choosing more. Opens on choosing when nothing is tracked.
  const [view, setView] = useState<"list" | "pick">(() => (tracking.watches.length ? "list" : "pick"));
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
    const add = (side: Watch["side"], item: VesselView | CargoView, m?: Match) => {
      const key = `${side}:${sideKey(side, item)}`;
      const g = byKey.get(key) ?? { key, side, item, all: [], shown: [] };
      if (m) g.all.push(m);
      byKey.set(key, g);
    };
    for (const m of matches) {
      const cw = cargoWatches.filter((w) => coversCargo(w, m.cargo));
      const vw = vesselWatches.filter((w) => coversVessel(w, m.vessel));
      if (cw.length) add("cargo", m.cargo, m);
      if (vw.length) add("vessel", m.vessel, m);
      for (const w of [...cw, ...vw]) if (m.score >= tracking.showMin) perWatch.set(w.id, (perWatch.get(w.id) ?? 0) + 1);
    }
    // Vessels and cargoes tracked one by one are listed even before they have a match.
    for (const w of tracking.watches)
      if (w.key) {
        const item = w.side === "vessel" ? vessels.find((v) => vesselKey(v) === w.key) : cargoes.find((c) => cargoKey(c) === w.key);
        if (item) add(w.side, item);
      }
    for (const g of byKey.values()) g.shown = g.all.filter((m) => m.score >= tracking.showMin);
    return { groups: [...byKey.values()], perWatch };
  }, [matches, tracking.watches, tracking.showMin, vessels, cargoes]);

  const visible = groups
    .map((g) => ({ ...g, shown: g.shown.filter(matchHas) }))
    .filter((g) => g.shown.length || (!q && tracking.watches.some((w) => w.key && w.side === g.side && w.key === sideKey(g.side, g.item))) || (q && has(q, ...(g.side === "vessel" ? [(g.item as VesselView).name] : [(g.item as CargoView).cargo, (g.item as CargoView).account]))));
  const best = (g: Group) => g.shown[0]?.score ?? 0;
  const ordered = (side: Watch["side"]) => visible.filter((g) => g.side === side).sort((a, b) => best(b) - best(a));
  const cargoGroups = ordered("cargo");
  const vesselGroups = ordered("vessel");

  const panel = (
    <section className="tracking">
      <header>
        <div className="tabs inner" role="tablist">
          <button role="tab" aria-selected={view === "list"} className={view === "list" ? "tab on" : "tab"} onClick={() => setView("list")}>
            Tracking <span>{tracking.watches.length.toLocaleString()}</span>
          </button>
          <button role="tab" aria-selected={view === "pick"} className={view === "pick" ? "tab on" : "tab"} onClick={() => setView("pick")}>
            Choose what to track
          </button>
        </div>
        <DesktopAlerts tracking={tracking} />
      </header>
      <div className="tracking-body">
        {view === "pick" ? (
          <TrackPicker vessels={vessels} cargoes={cargoes} tracking={tracking} />
        ) : tracking.watches.length ? (
          <>
            <AlertSettings tracking={tracking} />
            <WatchList tracking={tracking} counts={perWatch} />
          </>
        ) : (
          <p className="muted small">Nothing tracked yet. <button className="link" onClick={() => setView("pick")}>Choose what to track</button></p>
        )}
      </div>
    </section>
  );
  if (!tracking.watches.length)
    return (
      <>
        {panel}
        <HowMatched />
      </>
    );

  const exportRows = [...cargoGroups, ...vesselGroups].flatMap((g) => g.shown.map((m, i) => ({ ...m, rank: i + 1 })));

  return (
    <>
      {panel}

      <div className="results-bar matches-bar">
        <input className="filter" placeholder="Search matches: vessel, cargo, port, zone, charterer…" value={query} onChange={(e) => setQuery(e.target.value)} aria-label="Search matches" />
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
      <HowMatched />

      {!cargoGroups.length && !vesselGroups.length && (
        <p className="muted tab-empty">{q ? "No matches for that search." : "No matches at this level yet. Mail AI keeps looking as new emails come in."}</p>
      )}
      {cargoGroups.length > 0 && <h2 className="match-section">Vessels for your cargoes</h2>}
      {cargoGroups.map((g) => <MatchGroup key={g.key} g={g} tracking={tracking} />)}
      {vesselGroups.length > 0 && <h2 className="match-section">Cargoes for your vessels</h2>}
      {vesselGroups.map((g) => <MatchGroup key={g.key} g={g} tracking={tracking} />)}
    </>
  );
}

function MatchGroup({ g, tracking }: { g: Group; tracking: Tracking }) {
  const hidden = g.all.length - g.all.filter((m) => m.score >= tracking.showMin).length;
  const forCargo = g.side === "cargo";
  return (
    <section className="match-group">
      {forCargo ? <CargoHead c={g.item as CargoView} n={g.shown.length} hidden={hidden} /> : <VesselHead v={g.item as VesselView} n={g.shown.length} hidden={hidden} />}
      {g.shown.length === 0 ? (
        <p className="muted small">No matches at this level yet.</p>
      ) : (
        <div className="table-wrap">
          <table className="matches">
            <thead>
              {forCargo ? (
                <tr><th className="num" title="Rank">#</th><th>Suitability</th><th>Vessel</th><th className="num">DWT</th><th className="num">Built</th><th>Open</th><th>Open date</th><th>Size</th><th>Ballast</th><th>Timing</th></tr>
              ) : (
                <tr><th className="num" title="Rank">#</th><th>Suitability</th><th>Cargo</th><th>Load → discharge</th><th>Laycan</th><th>Account</th><th>Size</th><th>Ballast</th><th>Timing</th></tr>
              )}
            </thead>
            <tbody>
              {g.shown.map((m, i) => (
                <tr key={`${m.cargo.key}|${m.vessel.key}`} className={i === 0 ? "top" : undefined}>
                  <Suitability m={m} rank={i + 1} />
                  {forCargo ? (
                    <>
                      <td className="strong nowrap">{m.vessel.name}{tracking.isNew(m) && <NewTag />}</td>
                      <td className="num">{m.vessel.dwt_k != null ? `${m.vessel.dwt_k}K` : "–"}</td>
                      <td className="num">{m.vessel.built ?? "–"}</td>
                      <td><Place name={m.vessel.open_location} z={m.vessel.zone} /></td>
                      <td className="nowrap">{m.vessel.open_date ?? "–"}</td>
                    </>
                  ) : (
                    <>
                      <td className="strong nowrap">{cargoName(m.cargo)}{tracking.isNew(m) && <NewTag />}</td>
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
      )}
    </section>
  );
}
