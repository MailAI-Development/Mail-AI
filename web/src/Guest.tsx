/**
 * Drag-in mode: Mail AI without signing in. Emails are dragged in from Outlook, dropped as files or pasted;
 * they're read in the browser, extracted with a small free daily allowance, and kept in this browser only.
 */
import { useEffect, useRef, useState, type DragEvent } from "react";
import { signIn } from "./auth";
import { extractGuest, GuestLimit, guestAllowance, looksRelevant, pool } from "./extract";
import { ACCEPT, fromText, readFile, type Dropped } from "./dropped";
import { loadZones } from "./zones";
import { VesselStore, type StoredEmail } from "./store";
import { ClearButton, Results, useCounts } from "./Results";
import { Ping } from "./Brand";
import type { ZoneProps } from "./table";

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
  const [zonesReady, setZonesReady] = useState(false);
  const [zoneVersion, setZoneVersion] = useState(0);
  const [rowZones, setRowZones] = useState<Record<string, string>>({});
  const nextKey = useRef(0);
  const fileInput = useRef<HTMLInputElement>(null);
  const counts = useCounts(emails);

  useEffect(() => {
    loadZones().finally(() => setZonesReady(true));
    guestAllowance().then(setAllowance).catch(() => {});
    VesselStore.open("guest")
      .then(async (s) => (setEmails(await s.all()), setStore(s)))
      .catch(() => setStore(null));
  }, []);

  const update = (key: number, patch: Partial<Item>) => setItems((cur) => cur.map((i) => (i.key === key ? { ...i, ...patch } : i)));

  /** Read, skip what's saved or isn't a list, extract the rest. */
  async function add(sources: { name: string; read: () => Promise<Dropped> }[]) {
    if (!store || !sources.length) return;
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
    const files = [...(ev.dataTransfer.files ?? [])];
    if (files.length) return addFiles(files);
    // Text dragged from an email (a selection) rather than the email itself.
    const text = ev.dataTransfer.getData("text/plain");
    if (text.trim()) add([{ name: "Dragged text", read: () => fromText(text) }]);
  }

  function addPasted() {
    const text = pasted;
    if (!text.trim()) return;
    setPasted("");
    add([{ name: "Pasted email", read: () => fromText(text) }]);
  }

  async function clearAll() {
    if (!store) return;
    await store.clear();
    setEmails([]);
    setItems([]);
  }

  const busy = items.some((i) => i.state === "reading" || i.state === "waiting" || i.state === "extracting");
  const out = allowance?.left === 0;
  const zoneProps: ZoneProps = { zonesReady, zoneVersion, onPortZone: () => setZoneVersion((v) => v + 1), rowZones, setRowZones, fresh: new Set(), accountId: "guest" };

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
          Drag position lists and cargo orders straight from Outlook, or drop saved <b>.msg</b> / <b>.eml</b> files.
          Select several to add them at once.
        </p>
        <div className="drop-actions">
          <button className="primary" onClick={() => fileInput.current?.click()} disabled={!store}>Choose files</button>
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

      <Results
        emails={emails}
        zoneProps={zoneProps}
        footer={
          <p className="db-line muted small">
            Saved in this browser only.
            <ClearButton onClear={clearAll} />
          </p>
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
        Emails you add are opened in this browser; only their text is sent to be read, and none of it is kept on our servers.{" "}
        <button className="link" onClick={onLeave}>Back</button>
      </p>
    </main>
  );
}
