/** Walkthrough steps for the tables and Matches, shared by drag-in mode and the signed-in workspace (Tour.tsx). */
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
 * The tables, then Matches. `ready` runs first on each step (e.g. open the sample so there's something to show).
 * `sample`: the drag-in sample, where the tour may track its cargoes itself so there are matches to point at;
 * on real data it never changes what's tracked, and the steps that need matches are skipped until there are some.
 */
export function tableSteps({ ready = () => {}, sample = false }: { ready?: () => void; sample?: boolean } = {}): TourStep[] {
  const on = (tab: "Vessels" | "Cargoes" | "Matches", ...extra: (() => void)[]) => () => inTurn(ready, () => openTab(tab), ...extra);
  const pickerOpen = () => press(".tracking .tabs.inner .tab", "Choose what to track");
  const listOpen = () => press(".tracking .tabs.inner .tab", "Tracking");
  // The sample only: track its cargoes (if nothing is tracked yet) so there are matches to show.
  const sampleTracked = () => !sample || !!document.querySelector(".tracking .tabs.inner .tab span")?.textContent?.match(/[1-9]/);
  const trackSampleCargoes = [
    () => sampleTracked() || pickerOpen(),
    () => sampleTracked() || press(".tracking .seg button", "Cargoes"),
    () => sampleTracked() || press(".tracking .seg button", "One by one"),
    () => {
      const all = document.querySelector<HTMLInputElement>(".pick-list li.select-all input");
      if (!sampleTracked() && all && !all.checked) all.click();
    },
    listOpen,
  ];

  return [
    {
      target: ".results > .tabs",
      before: on("Vessels"),
      title: "Vessels and cargoes",
      body: <p>Every email becomes rows: <b>open vessels</b> on one tab, <b>cargo orders</b> (time charters marked TC) on the other. A ship in several emails is <b>one row</b>, with its latest position.</p>,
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
    // Matches (left out of the live site while it's being tested: these steps then find nothing and are skipped).
    {
      target: ".track-picker",
      before: on("Matches", pickerOpen),
      title: "Matches: choose what to track",
      body: <p>Track <b>cargoes</b> to find vessels for them, or <b>vessels</b> to find cargoes: tick them <b>one by one</b>, or track <b>a group</b>, like every Supramax cargo in ECSA.</p>,
    },
    {
      target: ".tracking-body",
      before: on("Matches", ...trackSampleCargoes),
      title: "Tracking and alerts",
      body: <p>Mail AI matches what you track <b>again whenever emails arrive</b>. Choose which matches <b>alert you</b>, and turn on <b>desktop alerts</b> if you like.</p>,
    },
    {
      target: "table.matches",
      before: on("Matches"),
      title: "Ranked matches",
      body: (
        <p>
          Rated <b>Best fit</b>, <b>Strong</b>, <b>Good</b> or <b>Possible</b>, with <b>size, ballast and timing</b> each marked ✓ fits, ~ close or ? not known.
          Search, filter by rating and export above; "How are matches found?" has the rules.
        </p>
      ),
    },
  ];
}
