/** Walkthrough steps for Matches and the tables, shared by drag-in mode and the signed-in workspace (Tour.tsx). */
import type { TourStep } from "./Tour";

/** Click a tab or button (the first under `selector` whose text includes `text`), unless it's already selected. */
export function press(selector: string, text?: string) {
  const el = [...document.querySelectorAll<HTMLElement>(selector)].find((e) => !text || e.textContent?.includes(text));
  if (el && el.getAttribute("aria-selected") !== "true" && el.getAttribute("aria-pressed") !== "true") el.click();
}

const openTab = (name: "Vessels" | "Cargoes" | "Matches") => press(".results > .tabs .tab", name);

/** Run actions one after another, giving the page a moment to redraw between them (each may open what the next clicks). */
const inTurn = (...actions: (() => void)[]) => actions.forEach((a, i) => setTimeout(a, i * 120));

/**
 * Matches, then the tables. `ready` runs first on each step (e.g. open the sample so there's something to show).
 * `sample`: the drag-in sample, where the tour may track its cargoes itself so there are matches to point at;
 * on real data it never changes what's tracked, and the steps that need matches are skipped until there are some.
 */
export function tableSteps({ ready = () => {}, sample = false }: { ready?: () => void; sample?: boolean } = {}): TourStep[] {
  const on = (tab: "Vessels" | "Cargoes" | "Matches", ...extra: (() => void)[]) => () => inTurn(ready, () => openTab(tab), ...extra);
  // The sample only: track its cargoes (if nothing is tracked yet) so there are matches to show.
  const sampleTracked = () => !sample || !!document.querySelector(".match-tabs");
  const trackSampleCargoes = [
    () => sampleTracked() || press(".tracking > header .seg button", "Vessels for my cargoes"),
    () => {
      const one = document.querySelector<HTMLDetailsElement>(".tracking details.pick-one");
      if (!sampleTracked() && one && !one.open) one.open = true;
    },
    () => {
      const all = document.querySelector<HTMLInputElement>(".pick-list li.select-all input");
      if (!sampleTracked() && all && !all.checked) all.click();
    },
  ];

  return [
    // Matches (these steps find nothing and are skipped until there are both vessels and cargoes).
    {
      target: ".tracking",
      before: on("Matches"),
      title: "Matches: choose what to match",
      body: <p>Pick <b>Vessels for my cargoes</b> or <b>Cargoes for my vessels</b>. Tap a <b>size and zone</b>, like Supramax in ECSA, or <b>pick specific cargoes or vessels</b> below it. Matches appear underneath straight away.</p>,
    },
    {
      target: ".tracking .alert-settings",
      before: on("Matches", ...trackSampleCargoes),
      title: "Alerts",
      body: <p>Mail AI matches again <b>whenever emails arrive</b>. Choose how good a match must be to <b>alert you</b>, for everything you match, and turn on <b>desktop alerts</b> if you like.</p>,
    },
    {
      target: "table.matches",
      before: on("Matches"),
      title: "Ranked matches",
      body: (
        <p>
          Rated <b>Best fit</b>, <b>Strong</b>, <b>Good</b> or <b>Possible</b>, with <b>size, ballast and timing</b> each marked ✓ fits, ~ close or ? not known.
          You see <b>Best fit</b> to start with: choose more under Show.
        </p>
      ),
    },
    // Then the tables.
    {
      target: ".results > .tabs",
      before: on("Vessels"),
      title: "Vessels and cargoes",
      body: <p>Every email becomes rows: <b>open vessels</b> on one tab, <b>cargo orders</b> (time charters marked TC) on the other.</p>,
    },
    {
      target: ".results tbody tr:first-child",
      before: on("Vessels"),
      title: "Working the list",
      body: <p>Click a heading to <b>sort</b>, and drag headings to <b>reorder columns</b>. <b>Pin</b> rows you're working to keep them on top, and click a zone to <b>correct it</b>; Mail AI remembers.</p>,
    },
    {
      target: ".results-bar",
      before: on("Vessels"),
      title: "Search, filter, export",
      body: <p><b>Search</b> by vessel, port or sender, <b>filter by zone</b> with the chips below, and <b>export to Excel</b> what you see.</p>,
    },
  ];
}
