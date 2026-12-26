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
      body: <p>Every email becomes rows: open vessels on one tab, cargo orders (time charters marked TC) on the other. A ship in several emails is one row, with its latest position.</p>,
    },
    {
      target: ".results tbody tr:first-child",
      before: on("Vessels"),
      title: "Working the list",
      body: <p>Click a heading to sort, and drag headings to reorder columns. Pin rows you're working to keep them on top, and click a zone to correct it; Mail AI remembers.</p>,
    },
    {
      target: ".results-bar",
      before: on("Vessels"),
      title: "Search, filter, export",
      body: <p>Search by vessel, port or sender, filter by zone with the chips below, and export what you see to Excel.</p>,
    },
    // Matches (left out of the live site while it's being tested: these steps then find nothing and are skipped).
    {
      target: ".track-picker",
      before: on("Matches", pickerOpen),
      title: "Matches: choose what to track",
      body: <p>Track cargoes to find vessels for them, or vessels to find cargoes: tick them one by one, or track a group, like every Supramax cargo in ECSA.</p>,
    },
    {
      target: ".tracking-body",
      before: on("Matches", ...trackSampleCargoes),
      title: "Tracking and alerts",
      body: <p>Mail AI matches what you track again whenever emails arrive. Choose which matches alert you, and turn on desktop alerts if you like.</p>,
    },
    {
      target: "table.matches",
      before: on("Matches"),
      title: "Ranked matches",
      body: (
        <p>
          Rated Best fit, Strong, Good or Possible, with size, ballast and timing each marked ✓ fits, ~ close or ? not known. Search, filter by rating and export
          above; "How are matches found?" has the rules.
        </p>
      ),
    },
  ];
}
