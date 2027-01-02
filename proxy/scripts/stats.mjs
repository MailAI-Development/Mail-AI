// Daily numbers for mailai.uk, read from the live database:  npm run stats   (or: npm run stats -- 30  for 30 days)
// Anonymous step counts (events), homepage try box and no-sign-in app (try_usage totals), new accounts and
// accounts that read emails (users, usage). Accounts created before 1 Dec 2026 are our own and are left out.
import { execFileSync } from "node:child_process";

const DAYS = Number(process.argv[2]) || 14;
const OURS_BEFORE = "2026-12-01";
const since = new Date(Date.now() - (DAYS - 1) * 864e5).toISOString().slice(0, 10);

function query(sql) {
  // Through a shell (npx is npx.cmd on Windows), so the query is one quoted argument; it never contains a double quote.
  const out = execFileSync(`npx wrangler d1 execute mailai --remote --json --command "${sql.replace(/\s+/g, " ")}"`, {
    encoding: "utf8", shell: true, stdio: ["ignore", "pipe", "ignore"],
  });
  return JSON.parse(out)[0].results;
}

const rows = {}; // day -> column -> n
const add = (day, col, n) => ((rows[day] ??= {})[col] = (rows[day][col] || 0) + n);

for (const r of query(`SELECT day, name, count FROM events WHERE day >= '${since}'`)) add(r.day, r.name, r.count);
for (const r of query(`SELECT day, key, count FROM try_usage WHERE day >= '${since}' AND key IN ('*', 'g*')`))
  add(r.day, r.key === "*" ? "try_box" : "app_emails", r.count);
for (const r of query(`SELECT substr(created_at, 1, 10) day, COUNT(*) n FROM users WHERE created_at >= '${OURS_BEFORE}' AND created_at >= '${since}' GROUP BY day`))
  add(r.day, "new_accounts", r.n);
for (const r of query(`SELECT s.day, COUNT(*) n, SUM(s.count) emails FROM usage s JOIN users u USING (user_id)
                       WHERE u.created_at >= '${OURS_BEFORE}' AND s.day >= '${since}' GROUP BY s.day`)) {
  add(r.day, "reading", r.n);
  add(r.day, "emails_read", r.emails);
}

const COLS = [
  ["home_visit", "Visits"], ["home_video", "Video"], ["home_sample", "Sample"], ["try_box", "Tried"],
  ["home_trial", "To app"], ["app_guest", "No sign-in"], ["app_sample", "App sample"], ["app_emails", "Pasted"],
  ["signin_click", "Sign-in"], ["new_accounts", "New accts"], ["reading", "Reading"], ["emails_read", "Emails"],
  ["plans_open", "Plans"], ["checkout_start", "Checkout"],
];
const days = [];
for (let d = new Date(since); d <= new Date(); d = new Date(+d + 864e5)) days.push(d.toISOString().slice(0, 10));
const table = days.map((day) => [day.slice(5), ...COLS.map(([k]) => rows[day]?.[k] || 0)]);
table.push(["Total", ...COLS.map((_, i) => table.reduce((s, r) => s + r[i + 1], 0))]);
const head = ["Day", ...COLS.map(([, h]) => h)];
const w = head.map((h, i) => Math.max(h.length, ...table.map((r) => String(r[i]).length)));
const line = (r) => r.map((v, i) => (i ? String(v).padStart(w[i]) : String(v).padEnd(w[i]))).join("  ");
console.log(line(head));
table.forEach((r, i) => (i === table.length - 1 && console.log(w.map((n) => "-".repeat(n)).join("  ")), console.log(line(r))));
console.log(`\nVisits, Video, Sample, To app, No sign-in, App sample, Sign-in, Plans, Checkout: anonymous counts (from 2 Jan 2027).
Tried: homepage try box uses. Pasted: emails extracted without signing in. New accts, Reading, Emails: accounts made
since ${OURS_BEFORE}, how many read emails that day, and how many emails. Your own browser: open mailai.uk/?nocount once.`);
