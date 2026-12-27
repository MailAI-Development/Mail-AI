/**
 * Smooth wheel scrolling by linear interpolation (lerp), the same as on mailai.uk (website/smooth-scroll.js):
 * each wheel turn moves a target, and every frame the page moves 7% of the way there.
 * Off for reduced motion and touch screens. Keyboard, scrollbar and areas that scroll on their own (tables, lists) stay native.
 */
export function initSmoothScroll() {
  if (matchMedia("(prefers-reduced-motion: reduce)").matches || matchMedia("(pointer: coarse)").matches) return;

  const LERP = 0.07;
  const root = document.documentElement;
  root.style.scrollBehavior = "auto"; // animated here; native smooth would fight each frame

  let target = window.scrollY;
  let current = window.scrollY;
  let running = false;
  let ours = false; // the next scroll event is from our own scrollTo

  // The page grows and shrinks as tables fill and tabs change, so the limit is read each time.
  const clamp = (v: number) => Math.max(0, Math.min(root.scrollHeight - window.innerHeight, v));

  function frame() {
    target = clamp(target);
    current += (target - current) * LERP;
    if (Math.abs(target - current) < 0.5) current = target;
    ours = true;
    window.scrollTo(0, current);
    if (current !== target) requestAnimationFrame(frame);
    else running = false;
  }

  /** Can something under the pointer scroll this way itself (a table, the pick list, a text box)? Then let it. */
  function canScroll(el: Element | null, dy: number) {
    for (; el && el !== document.body && el !== root; el = el.parentElement) {
      const s = getComputedStyle(el);
      if (/(auto|scroll)/.test(s.overflowY) && el.scrollHeight > el.clientHeight) {
        if ((dy < 0 && el.scrollTop > 0) || (dy > 0 && el.scrollTop + el.clientHeight < el.scrollHeight - 1)) return true;
      }
    }
    return false;
  }

  window.addEventListener(
    "wheel",
    (e) => {
      if (e.ctrlKey || e.metaKey) return; // pinch or browser zoom
      if (Math.abs(e.deltaX) > Math.abs(e.deltaY)) return; // sideways (wide tables): native
      if (canScroll(e.target as Element, e.deltaY)) return;
      if ((e.target as Element).closest?.("select, .tour-card")) return;
      const dy = e.deltaY * (e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? window.innerHeight : 1);
      e.preventDefault();
      if (!running) current = window.scrollY;
      target = clamp(target + dy);
      if (!running) (running = true), requestAnimationFrame(frame);
    },
    { passive: false },
  );

  // Keyboard, scrollbar, find in page, scrollIntoView: follow wherever the page went.
  window.addEventListener(
    "scroll",
    () => {
      if (ours) return void (ours = false);
      if (!running) target = current = window.scrollY;
    },
    { passive: true },
  );
}
