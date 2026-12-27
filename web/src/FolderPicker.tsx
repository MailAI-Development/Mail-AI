/** The Folders control: a dropdown of checkboxes, so several mail folders can be read at once. At least one stays chosen. */
import { useEffect, useRef, useState } from "react";
import type { Folder } from "./graph";

/** "Inbox", "Inbox and Positions", or "3 folders", for sentences like "Checking … every minute". */
export function folderNames(folders: Folder[] | null, ids: string[]): string {
  const chosen = (folders ?? []).filter((f) => ids.includes(f.id));
  if (chosen.length === 0) return "your folders";
  if (chosen.length === 1) return chosen[0].name;
  if (chosen.length === 2) return `${chosen[0].name} and ${chosen[1].name}`;
  return `${chosen.length} folders`;
}

const savedKey = (accountId: string) => `mailai-folders:${accountId}`;

/** The folders chosen last time on this account, if they still exist; otherwise the Inbox (or the first folder). */
export function initialFolders(folders: Folder[], accountId: string): string[] {
  try {
    const saved: unknown = JSON.parse(localStorage.getItem(savedKey(accountId)) ?? "null");
    if (Array.isArray(saved)) {
      const ids = folders.filter((f) => saved.includes(f.id)).map((f) => f.id);
      if (ids.length) return ids;
    }
  } catch {
    // ignore a broken saved value
  }
  const inbox = folders.find((f) => f.depth === 0 && /^inbox$/i.test(f.name)) ?? folders[0];
  return inbox ? [inbox.id] : [];
}

export function saveFolders(accountId: string, ids: string[]) {
  try {
    localStorage.setItem(savedKey(accountId), JSON.stringify(ids));
  } catch {
    // storage full or blocked: the choice just lasts for this visit
  }
}

export function FolderPicker({ folders, value, onChange, disabled }: {
  folders: Folder[] | null;
  value: string[];
  onChange: (ids: string[]) => void;
  disabled?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const down = (e: MouseEvent) => ref.current && !ref.current.contains(e.target as Node) && setOpen(false);
    const key = (e: KeyboardEvent) => e.key === "Escape" && setOpen(false);
    document.addEventListener("mousedown", down);
    document.addEventListener("keydown", key);
    return () => {
      document.removeEventListener("mousedown", down);
      document.removeEventListener("keydown", key);
    };
  }, [open]);
  useEffect(() => {
    if (disabled) setOpen(false);
  }, [disabled]);

  const chosen = (folders ?? []).filter((f) => value.includes(f.id));
  const summary = !folders
    ? "Loading folders…"
    : chosen.length === 0
      ? "Choose folders"
      : chosen.length === 1
        ? `${chosen[0].name} (${chosen[0].total})`
        : `${chosen[0].name} + ${chosen.length - 1} more`;

  function toggle(id: string) {
    if (!folders) return;
    const next = value.includes(id) ? value.filter((x) => x !== id) : [...value, id];
    if (next.length === 0) return; // keep at least one
    onChange(folders.filter((f) => next.includes(f.id)).map((f) => f.id)); // in folder-list order
  }

  return (
    <div className="field folder-pick" ref={ref}>
      <span id="folders-label">Folders</span>
      <button
        type="button" className="folder-btn" aria-haspopup="true" aria-expanded={open} aria-labelledby="folders-label folders-value"
        disabled={disabled || !folders} onClick={() => setOpen((o) => !o)}
      >
        <span id="folders-value">{summary}</span>
      </button>
      {open && folders && (
        <ul className="folder-menu" aria-label="Folders to read">
          {folders.map((f) => {
            const on = value.includes(f.id);
            return (
              <li key={f.id} style={{ paddingLeft: `calc(var(--space-3) + ${f.depth * 16}px)` }}>
                <label title={on && value.length === 1 ? "At least one folder stays chosen" : undefined}>
                  <input type="checkbox" checked={on} onChange={() => toggle(f.id)} disabled={on && value.length === 1} />
                  <span className="name">{f.name}</span>
                  <span className="count">{f.total.toLocaleString()}</span>
                </label>
              </li>
            );
          })}
        </ul>
      )}
    </div>
  );
}
