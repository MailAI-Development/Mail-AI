const MONTHS = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
const PART = { EARLY: 5, BEG: 3, BEGINNING: 3, MID: 15, MIDDLE: 15, END: 25, LATE: 25 } as Record<string, number>;

/**
 * Sort key (ms) for an open date like "25 MAR", "26-27 MAR", "30 MAR-1 APR", "EARLY APR" or "APR".
 * Uses the start of the window. The year is the one that puts the date nearest the email's
 * received date (positions are rarely more than a few months out). null if unparseable.
 */
export function openDateKey(openDate: string | null, receivedIso: string): number | null {
  if (!openDate) return null;
  const s = openDate.toUpperCase();
  const m = s.match(/\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\b/);
  if (!m) return null;
  const month = MONTHS.indexOf(m[1]);
  const before = s.slice(0, m.index);
  const dayMatch = before.match(/(\d{1,2})(?!.*\d)/) ?? before.match(/^\D*(\d{1,2})/);
  let day = dayMatch ? Number(dayMatch[1]) : 1;
  const firstNum = s.match(/^\s*(\d{1,2})/);
  if (firstNum && /^\s*\d{1,2}\s*[-/]/.test(s)) day = Number(firstNum[1]); // "26-27 MAR" -> 26
  const word = s.match(/\b(EARLY|BEG|BEGINNING|MID|MIDDLE|END|LATE)\b/);
  if (!dayMatch && word) day = PART[word[1]];
  const received = new Date(receivedIso);
  let best: number | null = null;
  for (const y of [received.getFullYear() - 1, received.getFullYear(), received.getFullYear() + 1]) {
    const t = new Date(y, month, Math.min(Math.max(day, 1), 31)).getTime();
    if (best === null || Math.abs(t - received.getTime()) < Math.abs(best - received.getTime())) best = t;
  }
  return best;
}

const DAY = 864e5;
const MONTH_RE = /\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\b/g;
const lastDay = (t: number) => {
  const d = new Date(t);
  return new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
};

/**
 * First and last day (ms) of an open date or laycan: "22-24 DEC", "30 DEC-1 JAN", "EARLY JAN", "2ND HALF DEC",
 * "DEC", "4 DEC ONWARDS", "SPOT-5 DEC", or "SPOT" / "PROMPT" / "PPT" (the week after the email). null if unreadable.
 */
export function dateWindow(s: string | null, receivedIso: string): [number, number] | null {
  if (!s) return null;
  const u = s.toUpperCase().trim();
  const received = new Date(receivedIso);
  const today = new Date(received.getFullYear(), received.getMonth(), received.getDate()).getTime();
  const spot = /^(SPOT|PROMPT|PPT|ASAP|DOP)\b/.test(u);
  const months = [...u.matchAll(MONTH_RE)];
  if (!months.length) return spot ? [today, today + 7 * DAY] : null;

  const half = u.match(/\b(1ST|FIRST|2ND|SECOND)\s+HALF\b/);
  const clean = u.replace(/\b(1ST|FIRST|2ND|SECOND)\s+HALF\b/, "");
  let start = spot ? today : openDateKey(clean, receivedIso);
  if (start == null) return null;
  if (half && /^(2ND|SECOND)/.test(half[1])) start += 15 * DAY;
  // "EARLY / MID / END JAN" with no day: the window is the 1st-10th, 11th-20th or 21st-end.
  const word = !spot && !/\d/.test(clean.slice(0, months[0].index)) && clean.match(/\b(EARLY|BEG|BEGINNING|MID|MIDDLE|END|LATE)\b/);
  if (word) {
    const d = new Date(start);
    start = new Date(d.getFullYear(), d.getMonth(), /^(EARLY|BEG)/.test(word[1]) ? 1 : /^MID/.test(word[1]) ? 11 : 21).getTime();
  }

  // The end: the last day written before the last month, or the end of the part of the month the words name.
  const last = months[months.length - 1];
  const prev = months.length > 1 ? months[months.length - 2] : null;
  const between = clean.slice(prev ? prev.index! + prev[0].length : 0, last.index);
  const dayNums = [...between.matchAll(/\d{1,2}/g)];
  const endMonth = MONTHS.indexOf(last[1]);
  const startDate = new Date(start);
  let year = startDate.getFullYear();
  if (endMonth < startDate.getMonth()) year++; // "30 DEC-1 JAN"
  let endDay: number;
  if (dayNums.length) endDay = Number(dayNums[dayNums.length - 1][0]);
  else if (half) endDay = /^(1ST|FIRST)/.test(half[1]) ? 15 : 31;
  else if (/\b(EARLY|BEG|BEGINNING)\b/.test(clean)) endDay = 10;
  else if (/\b(MID|MIDDLE)\b/.test(clean)) endDay = 20;
  else endDay = 31; // "END DEC", "LATE DEC", "DEC"
  const endFirst = new Date(year, endMonth, 1).getTime();
  let end = new Date(year, endMonth, Math.min(endDay, lastDay(endFirst))).getTime();
  if (/\b(ONWARDS?|ONW)\b/.test(clean)) end = Math.max(end, start + 14 * DAY);
  return [start, Math.max(start, end)];
}

/**
 * A laycan short enough for a table cell: alternatives ("15 JAN ONWARDS OR 25 JAN ONW OR 10 FEB ONWARDS") show the
 * first one and how many more, e.g. "15 JAN ONWARDS +2 more". Show the full text on hover; exports keep it whole.
 */
export function shortLaycan(s: string | null | undefined): string | null {
  if (!s) return null;
  const parts = s.split(/\s+OR\s+/i).map((p) => p.trim()).filter(Boolean);
  return parts.length > 1 ? `${parts[0]} +${parts.length - 1} more` : s;
}
