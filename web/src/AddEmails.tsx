/**
 * Signed in: add emails that never reached this mailbox (a list sent privately, to a colleague, on another account).
 * Copied and pasted (Ctrl+V anywhere on the page), or dropped / chosen as .msg / .eml / .txt files (or dragged from classic Outlook).
 * They're extracted like the rest (and count towards the daily limit), saved with the others, and matched with them.
 */
import { useEffect, useRef, useState, type DragEvent, type ReactNode } from "react";
import { extractEmail, looksRelevant, pool } from "./extract";
import { ACCEPT, fromText, htmlToText, readFile, type Dropped } from "./dropped";
import { LimitError } from "./account";
import { SignInNeeded } from "./auth";
import type { StoredEmail, VesselStore } from "./store";
import { Ping } from "./Brand";

const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString()} ${n === 1 ? one : many}`;

type Item = { key: number; name: string; state: "reading" | "extracting" | "done" | "skipped" | "known" | "failed"; detail?: string };

export function AddEmails({ store, disabled, onSaved, onLimit, children }: {
  store: VesselStore | null; disabled: boolean; onSaved: (e: StoredEmail) => void; onLimit: (err: LimitError) => void;
  /** Shown under "Or paste an email" (the forwarding address, when signed in). */
  children?: ReactNode;
}) {
  const [items, setItems] = useState<Item[]>([]);
  const [over, setOver] = useState(false);
  const [pasted, setPasted] = useState("");
  const [refOnly, setRefOnly] = useState(false); // dragged from new Outlook: only a reference, not the email
  const nextKey = useRef(0);
  const fileInput = useRef<HTMLInputElement>(null);
  const update = (key: number, patch: Partial<Item>) => setItems((cur) => cur.map((i) => (i.key === key ? { ...i, ...patch } : i)));

  async function add(sources: { name: string; read: () => Promise<Dropped> }[]) {
    if (!store || disabled || !sources.length) return;
    setRefOnly(false);
    const batch = sources.map((s) => ({ ...s, key: nextKey.current++ }));
    setItems((cur) => [...batch.map((b): Item => ({ key: b.key, name: b.name, state: "reading" })), ...cur].slice(0, 50));
    const ready: { key: number; e: Dropped }[] = [];
    for (const b of batch) {
      try {
        const e = await b.read();
        if ((await store.known([e.id])).size) update(b.key, { state: "known", name: e.subject || b.name, detail: "Already added" });
        else if (!looksRelevant(e.subject, e.body)) update(b.key, { state: "skipped", name: e.subject || b.name, detail: "Skipped: not a position list or cargo order (not counted)" });
        else (update(b.key, { state: "extracting", name: e.subject || b.name }), ready.push({ key: b.key, e }));
      } catch (err) {
        update(b.key, { state: "failed", detail: String((err as Error).message || err) });
      }
    }
    let limited = false;
    await pool(ready, 4, async ({ key, e }) => {
      if (limited) return update(key, { state: "failed", detail: "Not extracted: limit reached" });
      try {
        const { vessels, cargoes } = await extractEmail(e.subject, e.body);
        const saved: StoredEmail = { id: e.id, received: e.received, from: e.from, subject: e.subject, webLink: "", vessels, cargoes };
        await store.put(saved);
        onSaved(saved);
        update(key, { state: "done", detail: vessels.length || cargoes.length ? `${plural(vessels.length, "position")}, ${plural(cargoes.length, "cargo order")}` : "Nothing found" });
      } catch (err) {
        if (err instanceof LimitError) {
          limited = true;
          onLimit(err);
          return update(key, { state: "failed", detail: "Not extracted: limit reached" });
        }
        update(key, { state: "failed", detail: err instanceof SignInNeeded ? "Your Microsoft sign-in needs renewing" : String((err as Error).message || err) });
      }
    });
  }

  const addFiles = (files: FileList | File[]) => add([...files].map((f) => ({ name: f.name, read: () => readFile(f) })));

  function onDrop(ev: DragEvent) {
    ev.preventDefault();
    setOver(false);
    const files = [...(ev.dataTransfer.files ?? [])];
    if (files.length) return addFiles(files);
    if (ev.dataTransfer.getData("maillistrow")) return setRefOnly(true);
    const text = ev.dataTransfer.getData("text/plain");
    if (text.trim()) add([{ name: "Dragged text", read: () => fromText(text) }]);
  }

  // Ctrl+V anywhere on the page (outside a text box) adds the copied email; files dropped elsewhere aren't opened.
  useEffect(() => {
    function onPaste(e: ClipboardEvent) {
      if ((e.target as HTMLElement | null)?.closest("input, textarea, select, [contenteditable]")) return;
      const plain = e.clipboardData?.getData("text/plain") ?? "";
      const text = plain.trim() ? plain : htmlToText(e.clipboardData?.getData("text/html") ?? "");
      if (!text.trim()) return;
      e.preventDefault();
      add([{ name: "Pasted email", read: () => fromText(text) }]);
    }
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

  const busy = items.some((i) => i.state === "reading" || i.state === "extracting");
  return (
    <section
      className={over ? "add-own over" : "add-own"}
      onDragOver={(e) => (e.preventDefault(), (e.dataTransfer.dropEffect = "copy"), setOver(true))}
      onDragLeave={(e) => !e.currentTarget.contains(e.relatedTarget as Node) && setOver(false)}
      onDrop={onDrop}
    >
      <div className="add-own-row">
        <div>
          <h2>Add emails from elsewhere</h2>
          <p className="muted small">
            Open the email, press <kbd>Ctrl</kbd>+<kbd>A</kbd>, <kbd>Ctrl</kbd>+<kbd>C</kbd>, then <kbd>Ctrl</kbd>+<kbd>V</kbd> on this page, or drag and drop
            or choose saved <b>.msg</b> or <b>.eml</b> files. They're automatically matched.
          </p>
        </div>
        <button onClick={() => fileInput.current?.click()} disabled={!store || disabled}>Choose files</button>
        <input ref={fileInput} type="file" accept={ACCEPT} multiple hidden onChange={(e) => (e.target.files && addFiles(e.target.files), (e.target.value = ""))} />
      </div>
      <details className="paste">
        <summary>Or paste an email</summary>
        <label className="visually-hidden" htmlFor="own-paste">Email text</label>
        <textarea id="own-paste" rows={6} value={pasted} onChange={(e) => setPasted(e.target.value)} placeholder={"Subject: (optional first line)\n\nPaste the email here…"} />
        <button onClick={() => (add([{ name: "Pasted email", read: () => fromText(pasted) }]), setPasted(""))} disabled={!pasted.trim() || !store || disabled}>Add</button>
      </details>
      {children}
      {refOnly && (
        <p className="small error">
          The new Outlook only passes on a link to the email. Open it, press <kbd>Ctrl</kbd>+<kbd>A</kbd>, <kbd>Ctrl</kbd>+<kbd>C</kbd>, then <kbd>Ctrl</kbd>+<kbd>V</kbd> here instead.
        </p>
      )}
      {items.length > 0 && (
        <div className="drops" aria-live="polite">
          <p className="small">
            {busy ? <><Ping /> Reading emails…</> : "Done."} <button className="link" onClick={() => setItems([])} hidden={busy}>Clear list</button>
          </p>
          <ul>
            {items.map((i) => (
              <li key={i.key}>
                <span className="clip">{i.name}</span>
                <span className={i.state === "failed" ? "error" : "muted"}>{i.state === "reading" ? "Reading…" : i.state === "extracting" ? "Extracting…" : i.detail}</span>
              </li>
            ))}
          </ul>
        </div>
      )}
    </section>
  );
}
