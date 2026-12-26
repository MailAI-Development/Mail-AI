/** Walkthrough steps for the tables and Matches, shared by drag-in mode and the signed-in workspace (Tour.tsx). */
import type { TourStep } from "./Tour";

/** Click a tab or button (the first under `selector` whose text includes `text`), unless it's already selected. */
export function press(selector: string, text?: string) {
  const el = [...document.querySelectorAll<HTMLElement>(selector)].find((e) => !text || e.textContent?.includes(text));
  if (el && el.getAttribute("aria-selected") !== "true" && el.getAttribute("aria-pressed") !== "true") el.click();
}

const openTab = (name: "Vessels" | "Cargoes" | "Matches") => press(".results > .tabs .tab", name);

/**
 * The tables, then Matches. `ready` runs first on each step (e.g. open the sample so there's something to show).
 * `sample`: the drag-in sample, where the tour may track its cargoes itself so there are matches to point at;
 * on real data it never changes what's tracked, and the steps that need matches are skipped until there are some.
 */
export function tableSteps({ ready = () => {}, sample = false }: { ready?: () => void; sample?: boolean } = {}): TourStep[] {
  const on = (tab: "Vessels" | "Cargoes" | "Matches", extra?: () => void) => () => (ready(), openTab(tab), extra?.());
  const pickerOpen = () => press(".tracking .tabs.inner .tab", "Choose what to track");
  const listOpen = () => press(".tracking .tabs.inner .tab", "Tracking");
  const trackSampleCargoes = () => {
    if (!sample || document.querySelector(".watch-list li")) return listOpen();
    press(".tracking .seg button", "Cargoes");
    press(".tracking .seg button", "One by one");
    const all = document.querySelector<HTMLInputElement>(".pick-list li.select-all input");
    if (all && !all.checked) all.click();
    setTimeout(listOpen, 50);
  };

  return [
    {
      target: ".results > .tabs",
      before: on("Vessels"),
      title: "Your vessels and cargoes",
      body: <p>Every email becomes rows here: open vessels on one tab, cargo orders on the other. A ship seen in several emails is one row, with its latest position.</p>,
    },
    {
      target: ".results-bar .filter",
      before: on("Vessels"),
      title: "Search",
      body: <p>Type a vessel, port, zone or sender to narrow the list down straight away.</p>,
    },
    {
      target: ".results thead",
      before: on("Vessels"),
      title: "Sort and arrange",
      body: <p>Click a column heading to sort by it, and click again to reverse. Drag headings to put the columns in the order you like; Mail AI remembers it.</p>,
    },
    {
      target: ".results .chips",
      before: on("Vessels"),
      title: "Filter by zone",
      body: <p>Each open port is placed in a trading zone (SEAS, ECSA, Continent…). Click zones to show only those.</p>,
    },
    {
      target: ".results tbody button.zone",
      before: on("Vessels"),
      title: "Correct a zone",
      body: <p>If a port is in the wrong zone, or has none, click it and choose the right one. Mail AI remembers it for that port from then on.</p>,
    },
    {
      target: ".results tbody button.pin",
      before: on("Vessels"),
      title: "Pin what you're working",
      body: <p>Pin a vessel or cargo to keep it at the top while you work it. Pins stay until you unpin them.</p>,
    },
    {
      target: ".results-bar > button:last-child",
      before: on("Vessels"),
      title: "Export to Excel",
      body: <p>Exports exactly what you see, with your search and zone filters applied, as a spreadsheet.</p>,
    },
    {
      target: ".results > .tabs",
      before: on("Cargoes"),
      title: "Cargo orders",
      body: <p>The Cargoes tab works the same way: cargo and quantity, load and discharge ports, laycan and account. Time charters are marked TC, with delivery and redelivery.</p>,
    },
    // Matches (left out of the live site while it's being tested: these steps then find nothing and are skipped).
    {
      target: ".tracking > header",
      before: on("Matches"),
      title: "Matches: vessels for your cargoes",
      body: <p>Tell Mail AI which cargoes or vessels you care about, and it finds the vessels or cargoes that fit them, checking again every time new emails come in.</p>,
    },
    {
      target: ".track-picker .results-bar",
      before: on("Matches", pickerOpen),
      title: "Choose what to track",
      body: (
        <p>
          Track <b>cargoes</b> to find vessels for them, or <b>vessels</b> to find cargoes. Pick them <b>one by one</b>, or track <b>a group</b>, such as every
          Supramax cargo loading in ECSA, so new ones are included as they arrive.
        </p>
      ),
    },
    {
      target: ".pick-list",
      before: on("Matches", pickerOpen),
      title: "Tick what to track",
      body: <p>Tick the ones you want, or use Select all. Search the list to find one quickly.</p>,
    },
    {
      target: ".watch-list",
      before: on("Matches", trackSampleCargoes),
      title: "What you're tracking",
      body: <p>Everything you track is listed here with how many matches it has. Stop tracking any of them at any time.</p>,
    },
    {
      target: ".alert-settings",
      before: on("Matches", listOpen),
      title: "Alerts",
      body: (
        <p>
          Get alerted to good new matches: choose the level (Strong and better by default), or set one for each thing you track. Turn on desktop alerts to hear about
          them while Mail AI is open in a tab.
        </p>
      ),
    },
    {
      target: ".matches-bar",
      before: on("Matches"),
      title: "Search, filter and export matches",
      body: <p>Search the matches, choose how good a match has to be to show, and export them to Excel.</p>,
    },
    {
      target: "table.matches",
      before: on("Matches"),
      title: "Ranked matches",
      body: (
        <p>
          Each match is ranked and rated <b>Best fit</b>, <b>Strong</b>, <b>Good</b> or <b>Possible</b>. Size, ballast and timing are each marked ✓ fits, ~ close
          or ? not known, so you can see why at a glance. New matches are tagged.
        </p>
      ),
    },
    {
      target: ".how summary",
      before: on("Matches"),
      title: "How matches are found",
      body: <p>Open this for the exact rules: the size range for a cargo, ballast days between zones, and how arriving early or late counts.</p>,
    },
  ];
}
