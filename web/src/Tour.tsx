/**
 * An optional walkthrough: on a first visit a small card offers it, and if accepted it steps through the page,
 * highlighting one part at a time. Either answer is remembered in this browser, so the offer shows once;
 * `start()` replays it (the "Take the tour" links).
 */
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";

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
export function useTour(id: string, steps: TourStep[], ready = true) {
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

  const tour =
    mode === "offer" ? (
      <div className="tour-offer" role="dialog" aria-label="Walkthrough">
        <p>
          <b>New here?</b> Take a 30-second tour of how it works.
        </p>
        <div className="tour-actions">
          <button className="link" onClick={() => finish("skipped")}>No thanks</button>
          <button className="primary" onClick={start}>Show me</button>
        </div>
      </div>
    ) : mode === "on" ? (
      <Steps steps={steps} index={index} setIndex={setIndex} onEnd={finish} />
    ) : null;

  return { tour, start };
}

type Box = { top: number; left: number; width: number; height: number };
const PAD = 6;

function Steps({ steps, index, setIndex, onEnd }: { steps: TourStep[]; index: number; setIndex: (i: number) => void; onEnd: (how: "done" | "skipped") => void }) {
  const step = steps[index];
  const [box, setBox] = useState<Box | null>(null);
  const [card, setCard] = useState<{ top: number; left: number } | null>(null);
  const cardRef = useRef<HTMLDivElement>(null);
  const last = index === steps.length - 1;

  // Steps with nothing to point at are skipped (in the direction the person was going).
  const dir = useRef(1);
  const go = (i: number) => {
    dir.current = i >= index ? 1 : -1;
    if (i >= steps.length) return onEnd("done");
    setIndex(Math.max(0, i));
  };

  useEffect(() => {
    step.before?.();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [index]);

  // Find the target (it may appear a moment after `before`), bring it into view, and follow it on scroll and resize.
  useLayoutEffect(() => {
    let el: Element | null = null;
    let tries = 0;
    let raf = 0;
    const measure = () => {
      if (!el) return setBox(null);
      const r = el.getBoundingClientRect();
      setBox({ top: r.top - PAD, left: r.left - PAD, width: r.width + 2 * PAD, height: r.height + 2 * PAD });
    };
    const find = () => {
      if (!step.target) return setBox(null);
      el = document.querySelector(step.target);
      if (!el) {
        if (tries++ < 15) return void (raf = window.setTimeout(find, 60));
        // Still not there: skip this step, or end if it was the last.
        const next = index + dir.current;
        return next < 0 || next >= steps.length ? onEnd("done") : setIndex(next);
      }
      el.scrollIntoView({ block: "center", behavior: "smooth" });
      measure();
      setTimeout(measure, 350); // after the smooth scroll
    };
    find();
    window.addEventListener("resize", measure);
    window.addEventListener("scroll", measure, true);
    return () => {
      clearTimeout(raf);
      window.removeEventListener("resize", measure);
      window.removeEventListener("scroll", measure, true);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [index]);

  // Put the card below the highlight if it fits, else above, else over it; kept on screen.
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
    if (top + h > vh - m) top = box.top - h - m;
    if (top < m) top = Math.min(vh - h - m, Math.max(m, box.top + m));
    const left = Math.min(Math.max(m, box.left), vw - w - m);
    setCard({ top, left });
  }, [box, index]);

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
    <div className="tour" aria-live="polite">
      {box ? <div className="tour-spot" style={box} /> : <div className="tour-dim" />}
      <div
        ref={cardRef}
        className="tour-card"
        role="dialog"
        aria-label={step.title}
        tabIndex={-1}
        style={card ? { top: card.top, left: card.left } : { visibility: "hidden" }}
      >
        <p className="tour-count">
          {index + 1} of {steps.length}
        </p>
        <h2>{step.title}</h2>
        <div className="tour-body">{step.body}</div>
        <div className="tour-actions">
          <button className="link" onClick={() => onEnd("skipped")}>{last ? "Close" : "Skip tour"}</button>
          <span>
            {index > 0 && <button onClick={() => go(index - 1)}>Back</button>}
            <button className="primary" onClick={() => go(index + 1)}>{last ? "Done" : "Next"}</button>
          </span>
        </div>
      </div>
    </div>
  );
}
