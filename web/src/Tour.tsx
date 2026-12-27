/**
 * An optional walkthrough: on a first visit a small card offers it, and if accepted it steps through the page,
 * highlighting one part at a time. Either answer is remembered in this browser, so the offer shows once;
 * `start()` replays it (the "Take the tour" links).
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";
import { createPortal } from "react-dom";

export type TourStep = {
  /** CSS selector of what to highlight; a step whose target isn't on the page is skipped. No target: a card in the middle. */
  target?: string;
  title: string;
  body: ReactNode;
  /** Run before the step is shown (e.g. open the sample so there are tables to point at). */
  before?: () => void;
};

const seenKey = (id: string) => `mailai.tour.${id}`;
const hasSeen = (id: string) => {
  try {
    return localStorage.getItem(seenKey(id)) !== null;
  } catch {
    return true; // no storage: don't nag on every visit
  }
};
const markSeen = (id: string, how: "done" | "skipped") => {
  try {
    localStorage.setItem(seenKey(id), how);
  } catch {
    /* fine */
  }
};

/** The tour for one page: `<Tour />` goes in the page, `start()` replays it. */
export function useTour(id: string, steps: TourStep[], ready = true, covers = "") {
  const [mode, setMode] = useState<"off" | "offer" | "on">("off");
  const [index, setIndex] = useState(0);

  // First visit: offer it once the page has settled. In the test build (npm run dev) it's offered on every load.
  useEffect(() => {
    if (!ready || (hasSeen(id) && !import.meta.env.DEV)) return;
    const t = setTimeout(() => setMode((m) => (m === "off" ? "offer" : m)), 800);
    return () => clearTimeout(t);
  }, [id, ready]);

  const start = useCallback(() => (setIndex(0), setMode("on")), []);
  const finish = useCallback((how: "done" | "skipped") => (markSeen(id, how), setMode("off")), [id]);

  // Always on screen: a "Take the tour" button in the top bar (App.tsx leaves a slot for it).
  const [slot, setSlot] = useState<HTMLElement | null>(null);
  useEffect(() => setSlot(document.getElementById("tour-slot")), []);
  const button =
    slot && mode !== "on"
      ? createPortal(
          <button className="tour-btn" onClick={start} title="A short walkthrough of this page">
            Take the tour
          </button>,
          slot,
        )
      : null;

  const tour = (
    <>
      {button}
      {mode === "offer" ? (
        <div className="tour-offer" role="dialog" aria-label="Walkthrough">
          <p className="tour-offer-title">New here?</p>
          <p>Take a quick tour{covers ? `: ${covers}` : " of how it works"}.</p>
          <div className="tour-actions">
            <button className="link" onClick={() => finish("skipped")}>No thanks</button>
            <button className="primary" onClick={start}>Take the tour</button>
          </div>
        </div>
      ) : mode === "on" ? (
        <Steps steps={steps} index={index} setIndex={setIndex} onEnd={finish} />
      ) : null}
    </>
  );

  return { tour, start };
}

type Box = { top: number; left: number; width: number; height: number };

/** The part of an element that can be seen: clipped by scrolling boxes around it (a wide table) and by the window. */
function visibleRect(el: Element) {
  const r = el.getBoundingClientRect();
  let { top, left, right, bottom } = r;
  for (let p = el.parentElement; p && p !== document.body; p = p.parentElement) {
    const st = getComputedStyle(p);
    if (st.overflowX === "visible" && st.overflowY === "visible") continue;
    const c = p.getBoundingClientRect();
    if (st.overflowX !== "visible") (left = Math.max(left, c.left)), (right = Math.min(right, c.right));
    if (st.overflowY !== "visible") (top = Math.max(top, c.top)), (bottom = Math.min(bottom, c.bottom));
  }
  const vw = document.documentElement.clientWidth;
  left = Math.max(left, PAD);
  right = Math.min(right, vw - PAD);
  if (right < left) right = left;
  if (bottom < top) bottom = top;
  return { top, left, right, bottom };
}
const PAD = 6;

function Steps({ steps, index, setIndex, onEnd }: { steps: TourStep[]; index: number; setIndex: (i: number) => void; onEnd: (how: "done" | "skipped") => void }) {
  const step = steps[index];
  const [box, setBox] = useState<Box | null>(null);
  const [card, setCard] = useState<{ top: number; left: number } | null>(null);
  // The step the card shows: the last one whose target was found. Moving on, the card (and highlight) stay where they
  // are until the next target turns up, then glide over to it with the new text.
  const [shown, setShown] = useState(index);
  const cardRef = useRef<HTMLDivElement>(null);
  const current = steps[shown] ?? step;
  const last = shown === steps.length - 1;

  // Steps with nothing to point at are skipped (in the direction the person was going).
  const dir = useRef(1);
  const go = (i: number) => {
    dir.current = i >= index ? 1 : -1;
    if (i >= steps.length) return onEnd("done");
    setIndex(Math.max(0, i));
  };

  // Set the step up (`before` may switch tabs, in turns), then find its target, bring it into view and keep following it:
  // it's looked up again every quarter second, so a tab that switches a moment later, scrolling or resizing are all followed.
  useLayoutEffect(() => {
    step.before?.();
    if (!step.target) setShown(index);
    let el: Element | null = null;
    let waited = 0;
    let timer = 0;
    let last = "";
    const measure = () => {
      if (!el) return;
      const r = visibleRect(el);
      const b = { top: r.top - PAD, left: r.left - PAD, width: r.right - r.left + 2 * PAD, height: r.bottom - r.top + 2 * PAD };
      const key = JSON.stringify(b);
      if (key !== last) (last = key), setBox(b);
    };
    const look = () => {
      if (!step.target) return setBox(null);
      const found = document.querySelector(step.target);
      if (found && found !== el) {
        el = found;
        setShown(index);
        el.scrollIntoView({ block: "center", behavior: "smooth" });
      }
      if (!el) {
        waited += 1;
        if (waited > 16) {
          // Still not there after about 2 seconds: skip this step, or end if it was the last.
          const next = index + dir.current;
          return next < 0 || next >= steps.length ? onEnd("done") : setIndex(next);
        }
      }
      measure();
      timer = window.setTimeout(look, el ? 250 : 120);
    };
    // Give `before` a moment to switch tabs before looking (so the old tab's version isn't picked up first).
    timer = window.setTimeout(look, step.before ? 150 : 0);
    window.addEventListener("resize", measure);
    window.addEventListener("scroll", measure, true);
    return () => {
      clearTimeout(timer);
      window.removeEventListener("resize", measure);
      window.removeEventListener("scroll", measure, true);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [index]);

  // Put the card below the highlight (centred on it) if it fits, else above; a highlight too big for either (a tall panel) gets the card
  // in the bottom-right corner of the window, away from its heading and controls. Kept on screen.
  useLayoutEffect(() => {
    const c = cardRef.current;
    if (!c) return;
    const w = c.offsetWidth;
    const h = c.offsetHeight;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const m = 12;
    if (!box) return setCard({ top: Math.max(m, (vh - h) / 2), left: Math.max(m, (vw - w) / 2) });
    let top = box.top + box.height + m;
    let left = Math.min(Math.max(m, box.left + (box.width - w) / 2), vw - w - m); // centred on the highlight
    if (top + h > vh - m) top = box.top - h - m;
    if (top < m) (top = Math.max(m, vh - h - 24)), (left = Math.max(m, vw - w - 24));
    setCard({ top, left });
  }, [box, shown]);

  useEffect(() => {
    cardRef.current?.focus();
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onEnd("skipped");
      else if (e.key === "ArrowRight") go(index + 1);
      else if (e.key === "ArrowLeft" && index > 0) go(index - 1);
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [index]);

  return (
    // The page underneath stays usable during the tour (try the highlighted part); only Next moves on.
    <div className="tour" aria-live="polite">
      {box ? <div className="tour-spot" style={box} /> : <div className="tour-dim" />}
      <div
        ref={cardRef}
        className="tour-card"
        role="dialog"
        aria-label={current.title}
        tabIndex={-1}
        style={card ? { top: card.top, left: card.left } : { visibility: "hidden" }}
      >
        {/* Keyed by step, so each step's text fades in as the card moves to it. */}
        <div className="tour-text" key={shown}>
          <p className="tour-count">
            {shown + 1} of {steps.length}
          </p>
          <h2>{current.title}</h2>
          <div className="tour-body">{current.body}</div>
        </div>
        <div className="tour-actions">
          <button className="link" onClick={() => onEnd("skipped")}>{last ? "Close" : "Skip tour"}</button>
          <span>
            {shown > 0 && <button onClick={() => go(index - 1)}>Back</button>}
            <button className="primary" onClick={() => go(index + 1)}>{last ? "Done" : "Next"}</button>
          </span>
        </div>
      </div>
    </div>
  );
}
