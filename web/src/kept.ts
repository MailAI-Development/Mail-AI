/** State that outlives the component showing it, so switching tabs and back finds searches and filters as they were. */
import { useState, type Dispatch, type SetStateAction } from "react";

const kept = new Map<string, unknown>(); // for this visit only: a reload starts fresh

/** Like useState, but the value is kept under `key` while the page is open. */
export function useKept<T>(key: string, initial: T | (() => T)): [T, Dispatch<SetStateAction<T>>] {
  const [value, setValue] = useState<T>(() =>
    kept.has(key) ? (kept.get(key) as T) : typeof initial === "function" ? (initial as () => T)() : initial,
  );
  const set: Dispatch<SetStateAction<T>> = (next) =>
    setValue((cur) => {
      const v = typeof next === "function" ? (next as (c: T) => T)(cur) : next;
      kept.set(key, v);
      return v;
    });
  return [value, set];
}
