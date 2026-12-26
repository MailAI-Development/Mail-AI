/**
 * Drag-in mode: Mail AI without signing in. Emails are dragged in from Outlook, dropped as files or pasted;
 * they're read in the browser, extracted with a small free daily allowance, and kept in this browser only.
 */
import { useEffect, useRef, useState, type DragEvent } from "react";
import { signIn } from "./auth";
import { extractGuest, GuestLimit, guestAllowance, looksRelevant, pool } from "./extract";
import { ACCEPT, fromText, htmlToText, readFile, type Dropped } from "./dropped";
import { loadZones } from "./zones";
import { sample } from "./sample";
import { VesselStore, type StoredEmail } from "./store";
import { ClearButton, Results, useCounts } from "./Results";
import { Ping } from "./Brand";
import type { ZoneProps } from "./table";
import { useTour, type TourStep } from "./Tour";

const PARALLEL = 4;
const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString()} ${n === 1 ? one : many}`;

type Item = { key: number; name: string; state: "reading" | "waiting" | "extracting" | "done" | "skipped" | "known" | "failed" | "limit"; detail?: string };

export function Guest({ onLeave }: { onLeave: () => void }) {
  const [store, setStore] = useState<VesselStore | null>(null);
  const [emails, setEmails] = useState<StoredEmail[]>([]);
  const [allowance, setAllowance] = useState<{ left: number; limit: number } | null>(null);
  const [limitHit, setLimitHit] = useState<GuestLimit["reason"] | null>(null);
  const [items, setItems] = useState<Item[]>([]);
  const [over, setOver] = useState(false);
  const [pasted, setPasted] = useState("");
  // Subjects of emails dragged from new Outlook / Outlook on the web, which hand over only a reference, not the email.
  const [refOnly, setRefOnly] = useState<string[] | null>(null);
  const [zonesReady, setZonesReady] = useState(false);
  const [zoneVersion, setZoneVersion] = useState(0);
  const [rowZones, setRowZones] = useState<Record<string, string>>({});
  // The sample list ("Try a sample list"): shown in place of your own emails until you add one or close it.
  const [demo, setDemo] = useState<ReturnType<typeof sample> | null>(null);
  const demoNotice = useRef<HTMLDivElement>(null);
  const nextKey = useRef(0);
  const fileInput = useRef<HTMLInputElement>(null);
  const counts = useCounts(emails);

  useEffect(() => {
    loadZones().finally(() => setZonesReady(true));
    guestAllowance().then(setAllowance).catch(() => {});
    // /app/?try&sample opens straight onto the sample list.
    if (new URLSearchParams(window.location.search).has("sample")) setDemo(sample());
    // Dev only: /?try&test loads the bigger test set for Matches.
    if (import.meta.env.DEV && new URLSearchParams(window.location.search).has("test")) import("./testdata").then((m) => setDemo(m.testData()));
    VesselStore.open("guest")
      .then(async (s) => (setEmails(await s.all()), setStore(s)))
      .catch(() => setStore(null));
  }, []);

  const update = (key: number, patch: Partial<Item>) => setItems((cur) => cur.map((i) => (i.key === key ? { ...i, ...patch } : i)));

  /** Read, skip what's saved or isn't a list, extract the rest. */
  async function add(sources: { name: string; read: () => Promise<Dropped> }[]) {
    if (!store || !sources.length) return;
    setDemo(null);
    const batch = sources.map((s) => ({ ...s, key: nextKey.current++ }));
    setItems((cur) => [...batch.map((b): Item => ({ key: b.key, name: b.name, state: "reading" })), ...cur]);

    const ready: { key: number; e: Dropped }[] = [];
    for (const b of batch) {
      try {
        const e = await b.read();
        if ((await store.known([e.id])).size) update(b.key, { state: "known", detail: "Already added" });
        else if (!looksRelevant(e.subject, e.body)) update(b.key, { state: "skipped", detail: "Skipped: not a position list or cargo order (not counted)" });
        else {
          update(b.key, { state: "waiting", name: e.subject || b.name });
          ready.push({ key: b.key, e });
        }
      } catch (err) {
        update(b.key, { state: "failed", detail: String((err as Error).message || err) });
      }
    }

    let limited = false;
    await pool(ready, PARALLEL, async ({ key, e }) => {
      if (limited) return update(key, { state: "limit", detail: "Not extracted: today's free emails are used up" });
      update(key, { state: "extracting" });
      try {
        const { vessels, cargoes, left, limit } = await extractGuest(e.subject, e.body);
        const saved: StoredEmail = { id: e.id, received: e.received, from: e.from, subject: e.subject, webLink: "", vessels, cargoes };
        await store.put(saved);
        setEmails((cur) => [...cur.filter((x) => x.id !== saved.id), saved]);
        setAllowance((a) => ({ left: Math.min(left, a?.left ?? left), limit }));
        update(key, {
          state: "done",
          detail: vessels.length || cargoes.length ? `${plural(vessels.length, "position")}, ${plural(cargoes.length, "cargo order")}` : "Nothing found",
        });
      } catch (err) {
        if (err instanceof GuestLimit) {
          limited = true;
          setLimitHit(err.reason);
          setAllowance({ left: 0, limit: err.limit });
          return update(key, { state: "limit", detail: "Not extracted: today's free emails are used up" });
        }
        update(key, { state: "failed", detail: String((err as Error).message || err) });
      }
    });
  }

  const addFiles = (files: FileList | File[]) => add([...files].map((f) => ({ name: f.name, read: () => readFile(f) })));

  function onDrop(ev: DragEvent) {
    ev.preventDefault();
    setOver(false);
    setRefOnly(null);
    const files = [...(ev.dataTransfer.files ?? [])];
    if (files.length) return addFiles(files);
    // New Outlook and Outlook on the web: a "maillistrow" with ids and subjects only, never the email's contents.
    const row = ev.dataTransfer.getData("maillistrow");
    if (row) {
      let subjects: string[] = [];
      try {
        subjects = (JSON.parse(row) as { subjects?: string[] }).subjects ?? [];
      } catch {
        /* shown without subjects */
      }
      return setRefOnly(subjects);
    }
    // Text dragged from an email (a selection) rather than the email itself.
    const text = ev.dataTransfer.getData("text/plain");
    if (text.trim()) add([{ name: "Dragged text", read: () => fromText(text) }]);
  }

  // Ctrl+V anywhere on the page (outside a text box) adds the copied email.
  useEffect(() => {
    function onPaste(e: ClipboardEvent) {
      const t = e.target as HTMLElement | null;
      if (t?.closest("input, textarea, [contenteditable]")) return;
      const plain = e.clipboardData?.getData("text/plain") ?? "";
      const text = plain.trim() ? plain : htmlToText(e.clipboardData?.getData("text/html") ?? "");
      if (!text.trim()) return;
      e.preventDefault();
      setRefOnly(null);
      add([{ name: "Pasted email", read: () => fromText(text) }]);
    }
    // Something dropped outside the box shouldn't make the browser open or download it.
    const block = (e: Event) => e.preventDefault();
    document.addEventListener("paste", onPaste);
    window.addEventListener("dragover", block);
    window.addEventListener("drop", block);
    return () => {
      document.removeEventListener("paste", onPaste);
      window.removeEventListener("dragover", block);
      window.removeEventListener("drop", block);
    };
  });

  function addPasted() {
    const text = pasted;
    if (!text.trim()) return;
    setPasted("");
    add([{ name: "Pasted email", read: () => fromText(text) }]);
  }

  function showSample() {
    setDemo(sample());
    setRefOnly(null);
    requestAnimationFrame(() => demoNotice.current?.scrollIntoView({ behavior: "smooth", block: "start" }));
  }

  /** Dev only: the bigger test set (testdata.ts), loaded on demand so it's never in the live build. */
  async function showTestData() {
    const { testData } = await import("./testdata");
    setDemo(testData());
    setRefOnly(null);
    requestAnimationFrame(() => demoNotice.current?.scrollIntoView({ behavior: "smooth", block: "start" }));
  }

  async function clearAll() {
    if (!store) return;
    await store.clear();
    setEmails([]);
    setItems([]);
  }

  // First visit: an optional walkthrough. The table steps open the sample if there's nothing to show yet.
  const ensureTables = () => !demo && counts.vessels + counts.cargoes === 0 && showSample();
  const steps: TourStep[] = [
    {
      target: ".drop",
      title: "Bring your emails in",
      body: <p>Drop saved <b>.msg</b> or <b>.eml</b> files here, several at once if you like, or drag emails straight from classic Outlook.</p>,
    },
    {
      target: ".drop > p",
      title: "On new Outlook? Copy and paste",
      body: (
        <p>
          Open a position list or cargo order, press <kbd>Ctrl</kbd>+<kbd>A</kbd> then <kbd>Ctrl</kbd>+<kbd>C</kbd>, and press <kbd>Ctrl</kbd>+<kbd>V</kbd> anywhere on
          this page.
        </p>
      ),
    },
    {
      target: ".drop-actions .badge",
      title: "Free, no sign-in",
      body: <p>You get {allowance?.limit ?? 20} free emails a day. Emails that aren't position lists or cargo orders are skipped and don't count.</p>,
    },
    {
      target: ".results .tabs",
      before: ensureTables,
      title: "Your vessels and cargoes",
      body: <p>Every email becomes rows here: open vessels on one tab, cargo orders on the other. A ship seen in several emails is one row, with its latest position.</p>,
    },
    {
      target: ".results-bar",
      before: ensureTables,
      title: "Search and export",
      body: <p>Search by vessel, port or sender, sort by any column, and export what you see to Excel.</p>,
    },
    {
      target: ".results .chips",
      before: ensureTables,
      title: "Filter by zone",
      body: <p>Each open port is placed in a trading zone. Click a zone to show only those, or click a row's zone to correct it, and Mail AI remembers.</p>,
    },
    {
      target: ".bar .who .link",
      title: "Want it automatic?",
      body: <p>Sign in with Microsoft and Mail AI reads your inbox itself and keeps these tables up to date as emails arrive. Free for 7 days, no card.</p>,
    },
  ];
  const { tour, start: startTour } = useTour("guest", steps, !!store);

  const busy = items.some((i) => i.state === "reading" || i.state === "waiting" || i.state === "extracting");
  const out = allowance?.left === 0;
  const zoneProps: ZoneProps = { zonesReady, zoneVersion, onPortZone: () => setZoneVersion((v) => v + 1), rowZones, setRowZones, fresh: new Set(), accountId: demo ? "sample" : "guest" };

  return (
    <main className="work guest">
      <section
        className={over ? "drop over" : "drop"}
        onDragOver={(e) => (e.preventDefault(), (e.dataTransfer.dropEffect = "copy"), setOver(true))}
        onDragLeave={(e) => !e.currentTarget.contains(e.relatedTarget as Node) && setOver(false)}
        onDrop={onDrop}
      >
        <h1>Drop emails here</h1>
        <p className="muted">
          Drop saved <b>.msg</b> or <b>.eml</b> files, or drag emails straight from classic Outlook.
          <br />
          Or open an email, select it all and copy it (<kbd>Ctrl</kbd>+<kbd>A</kbd>, <kbd>Ctrl</kbd>+<kbd>C</kbd>), then press <kbd>Ctrl</kbd>+<kbd>V</kbd> on this page.
        </p>
        <div className="drop-actions">
          <button className="primary" onClick={() => fileInput.current?.click()} disabled={!store}>Choose files</button>
          <button onClick={showSample}>Try a sample list</button>
          {import.meta.env.DEV && <button onClick={showTestData}>Load test data (dev)</button>}
          <input ref={fileInput} type="file" accept={ACCEPT} multiple hidden onChange={(e) => (e.target.files && addFiles(e.target.files), (e.target.value = ""))} />
          {allowance && (
            <span className={out ? "badge off" : "badge"} title="Emails that aren't position lists or cargo orders are skipped and don't count.">
              {allowance.left} of {allowance.limit} free emails left today
            </span>
          )}
        </div>
        <details className="paste">
          <summary>Or paste an email</summary>
          <label className="visually-hidden" htmlFor="paste-text">Email text</label>
          <textarea id="paste-text" rows={8} value={pasted} onChange={(e) => setPasted(e.target.value)}
            placeholder={"Subject: (optional first line)\n\nPaste the email here…"} />
          <button onClick={addPasted} disabled={!pasted.trim() || !store}>Add</button>
        </details>
      </section>

      {refOnly && (
        <div className="notice ref-only" role="alert">
          <div>
            <p>
              <b>{refOnly.length === 1 ? `"${refOnly[0]}"` : refOnly.length > 1 ? `${refOnly.length} emails` : "That email"}</b>{" "}
              came from the new Outlook, which only passes on a link to the email, not the email itself.
            </p>
            <p className="muted small">
              Instead, open the email, click into its text, press <kbd>Ctrl</kbd>+<kbd>A</kbd> then <kbd>Ctrl</kbd>+<kbd>C</kbd>, and
              press <kbd>Ctrl</kbd>+<kbd>V</kbd> here. Or sign in with Microsoft and Mail AI reads your inbox itself, no copying needed.
            </p>
          </div>
          <button className="link" onClick={() => setRefOnly(null)}>Dismiss</button>
        </div>
      )}

      {limitHit && (
        <p className="notice">
          {limitHit === "busy"
            ? "Free extractions are busy today."
            : `That's today's ${allowance?.limit ?? ""} free emails.`}{" "}
          Sign in with Microsoft for a free 7-day trial: Mail AI then reads your inbox itself, no dragging needed.
          <button className="link" onClick={() => signIn()}>Sign in</button>
        </p>
      )}

      {items.length > 0 && (
        <section className="status drops" aria-live="polite">
          <p>
            {busy && <Ping />} {busy ? "Reading emails…" : "Done."}
          </p>
          <ul>
            {items.map((i) => (
              <li key={i.key} className={i.state}>
                <span className="clip">{i.name}</span>
                <span className={i.state === "failed" || i.state === "limit" ? "error" : "muted"}>
                  {i.state === "reading" ? "Reading…" : i.state === "waiting" ? "Waiting…" : i.state === "extracting" ? "Extracting…" : i.detail}
                </span>
              </li>
            ))}
          </ul>
        </section>
      )}

      {demo && (
        <div className="notice sample" ref={demoNotice}>
          <div>
            <p>
              Here's a sample extraction of {demo.raw.length === 3 ? "three" : demo.raw.length} made-up broker emails below.
            </p>
            <details>
              <summary>See the emails it read</summary>
              {demo.raw.map((e) => (
                <article key={e.id}>
                  <p className="small"><b>{e.subject}</b> <span className="muted">from {e.from}</span></p>
                  <pre>{e.body}</pre>
                </article>
              ))}
            </details>
          </div>
          <button className="link" onClick={() => setDemo(null)}>Close sample</button>
        </div>
      )}

      <Results
        emails={demo ? demo.emails : emails}
        zoneProps={zoneProps}
        footer={
          demo ? (
            null
          ) : (
            <p className="db-line muted small">
              Saved in this browser only.
              <ClearButton onClear={clearAll} />
            </p>
          )
        }
      />

      {(counts.vessels + counts.cargoes > 0 || limitHit) && (
        <section className="upsell">
          <div>
            <h2>Want this for every email, as it arrives?</h2>
            <p className="muted">Connect your Outlook and Mail AI fills these tables itself, no dragging. Free for 7 days, no card.</p>
          </div>
          <button className="primary" onClick={() => signIn()}>Sign in with Microsoft</button>
        </section>
      )}

      <p className="disclaimer">
        Mail AI can make mistakes. Check important details against the original email.{" "}
        Your emails stay private.{" "}
        <button className="link" onClick={startTour}>Take the tour</button>{" "}
        <button className="link" onClick={onLeave}>Back</button>
      </p>
      {tour}
    </main>
  );
}
