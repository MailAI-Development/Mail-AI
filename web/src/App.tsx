import { useEffect, useRef, useState } from "react";
import type { AccountInfo } from "@azure/msal-browser";
import { count } from "./count";
import { ackForwarded, collectForwarded, forwardedId, type ForwardedItem } from "./forward";
import { ForwardAddress } from "./ForwardAddress";
import { initAuth, renewSignIn, signIn, signOut, SignInNeeded } from "./auth";
import { listFolders, listMessages, type Folder, type Message } from "./graph";
import { FolderPicker, folderNames, initialFolders, saveFolders } from "./FolderPicker";
import { extractEmail, looksRelevant, pool } from "./extract";
import { loadZones } from "./zones";
import { KEEP_OPTIONS, keepDays, keepSince, setKeepDays, VesselStore, type StoredEmail } from "./store";
import { confirmCheckout, fetchStatus, LimitError, openBillingPortal, PLAN_INFO, type Status } from "./account";
import { Plans } from "./Plans";
import { Lockup, Mark, Ping, ThemeToggle, Wake } from "./Brand";
import { currentTheme, setTheme } from "./theme";
import type { ZoneProps } from "./table";
import { ClearButton, Results, useCounts } from "./Results";
import { Guest } from "./Guest";
import { useTour, type TourStep } from "./Tour";
import { tableSteps } from "./tourSteps";
import { AddEmails } from "./AddEmails";

type Progress = { checked: number; known: number; relevant: number; done: number; found: number; cargoes: number; failed: { subject: string; error: string }[]; signIn: boolean };

const PARALLEL = 6;
const day = (d: Date) => d.toISOString().slice(0, 10);
export default function App() {
  const [phase, setPhase] = useState<"loading" | "out" | "guest" | "in" | "error">("loading");
  const [account, setAccount] = useState<AccountInfo | null>(null);
  const [authError, setAuthError] = useState("");
  const [theme, setThemeState] = useState(currentTheme());
  const toggleTheme = () => {
    const next = theme === "light" ? "dark" : "light";
    setTheme(next);
    setThemeState(next);
  };

  useEffect(() => {
    initAuth()
      .then((a) => {
        setAccount(a);
        // ?signin (the website's "Sign in" links): straight to Microsoft, not the welcome page.
        if (new URLSearchParams(window.location.search).has("signin")) {
          history.replaceState(null, "", window.location.pathname); // so coming back (or cancelling) doesn't loop
          if (!a) return void signIn();
        }
        // Signed out: drag-in mode if asked for (?try or ?sample, or chosen before in this browser), else the welcome page.
        const q = new URLSearchParams(window.location.search);
        const wantsGuest = q.has("try") || q.has("sample") || localStorage.getItem(GUEST_KEY) === "1";
        setPhase(a ? "in" : wantsGuest ? "guest" : "out");
        count(a ? "app_signed_in" : wantsGuest ? "app_guest" : "app_signed_out", true);
      })
      .catch((e) => {
        setAuthError(String(e?.errorCode || e?.message || e));
        setPhase("error");
      });
  }, []);

  return (
    <div className="shell">
      <header className="bar">
        {/* The logo goes back to the homepage (mailai.uk; the test build has no homepage of its own). */}
        <a className="home" href={import.meta.env.DEV ? "https://mailai.uk/" : "/"} aria-label="Mail AI home">
          <Lockup height={32} />
        </a>
        <span className="who">
          {account && (
            <>
              {account.username}
              <button className="link" onClick={() => signOut()}>Sign out</button>
            </>
          )}
          <span id="tour-slot" />
          {phase === "guest" && <button className="link" onClick={() => signIn()}>Sign in</button>}
          <ThemeToggle theme={theme} onToggle={toggleTheme} />
        </span>
      </header>
      {phase === "loading" && <p className="center muted">Loading…</p>}
      {phase === "error" && (
        <div className="center">
          <p>Sign-in didn't complete ({authError}).</p>
          <button className="primary" onClick={() => signIn()}>Try again</button>
        </div>
      )}
      {phase === "out" && <SignedOut onTry={() => (localStorage.setItem(GUEST_KEY, "1"), setPhase("guest"), count("app_guest", true))} />}
      {phase === "guest" && <Guest onLeave={() => (localStorage.removeItem(GUEST_KEY), setPhase("out"))} />}
      {phase === "in" && account && <Workspace accountId={account.homeAccountId} />}
    </div>
  );
}

const GUEST_KEY = "mailai.guest";

function SignedOut({ onTry }: { onTry: () => void }) {
  return (
    <main className="welcome">
      <Mark size={88} />
      <h1 className="title">Welcome to Mail AI</h1>
      <p className="lede">Start getting vessel positions out of your inbox.</p>
      <button className="primary big" onClick={() => signIn()}>Sign in with Microsoft</button>
      <button className="link try-guest" onClick={onTry}>Try without signing in</button>
      <p className="small muted about"><a href="https://mailai.uk/">What is Mail AI?</a></p>
    </main>
  );
}

function Workspace({ accountId }: { accountId: string }) {
  const [folders, setFolders] = useState<Folder[] | null>(null);
  const [folderErr, setFolderErr] = useState("");
  const [folderIds, setFolderIds] = useState<string[]>([]);
  const [from, setFrom] = useState(day(new Date(Date.now() - 7 * 864e5)));
  const [to, setTo] = useState(day(new Date()));
  const [running, setRunning] = useState(false);
  const [progress, setProgress] = useState<Progress | null>(null);
  const [store, setStore] = useState<VesselStore | null>(null);
  const [emails, setEmails] = useState<StoredEmail[]>([]);
  const [keep, setKeep] = useState(keepDays());
  const [listening, setListening] = useState(false);
  const [listenInfo, setListenInfo] = useState<{ checked: Date | null; found: number; error: string; signIn: boolean }>({ checked: null, found: 0, error: "", signIn: false });
  const [fresh, setFresh] = useState<Set<string>>(new Set()); // rows that arrived while listening
  const [zonesReady, setZonesReady] = useState(false);
  const [zoneVersion, setZoneVersion] = useState(0); // bumps when the user overrides a port's zone
  // Zones set by hand on rows with no place (nothing to remember them by, so they last for this visit).
  const [rowZones, setRowZones] = useState<Record<string, string>>({});
  const [status, setStatus] = useState<Status | null>(null);
  const [limitHit, setLimitHit] = useState<LimitError["reason"] | null>(null);
  const [showPlans, setShowPlans] = useState(false);
  const [notice, setNotice] = useState<"paid" | null>(null);
  // After an extraction: offer to keep listening (once per visit, unless declined).
  const [offerListen, setOfferListen] = useState(false);
  const listenDeclined = useRef(false);
  const stop = useRef(false);
  const busy = useRef(false); // a scan or a listening check is reading mail

  useEffect(() => {
    loadZones().finally(() => setZonesReady(true));
    const params = new URLSearchParams(window.location.search);
    const session = params.get("checkout");
    if (session) {
      history.replaceState(null, "", window.location.pathname); // don't re-confirm on reload
      confirmCheckout(session).then((s) => (setStatus(s), setNotice("paid"))).catch(() => fetchStatus().then(setStatus));
    } else {
      fetchStatus().then(setStatus).catch(() => {});
    }
  }, []);

  useEffect(() => {
    listFolders()
      .then((fs) => {
        setFolders(fs);
        setFolderIds(initialFolders(fs, accountId));
      })
      .catch((e) => setFolderErr(String(e.message || e)));
  }, []);

  // Open this account's database, drop anything past the keep window, load the rest.
  useEffect(() => {
    VesselStore.open(accountId)
      .then(async (s) => {
        await s.prune(keepSince());
        setEmails(await s.all());
        setStore(s);
      })
      .catch(() => setStore(null));
  }, [accountId]);

  async function changeKeep(days: number) {
    setKeepDays(days);
    setKeep(days);
    if (store && (await store.prune(keepSince(days)))) setEmails(await store.all());
    if (from < day(keepSince(days))) setFrom(day(keepSince(days)));
  }

  async function clearAll() {
    if (!store) return;
    await store.clear();
    setEmails([]);
    setFresh(new Set());
    setProgress(null);
  }

  /**
   * Extract the emails we haven't seen before and save them. Shared by a scan and by listening.
   * Returns false if the plan's limit stopped it.
   */
  async function take(page: Message[], p: Progress, live: boolean): Promise<boolean> {
    if (!store) return true;
    p.checked += page.length;
    const seen = await store.known(page.map((m) => m.id));
    const unseen = page.filter((m) => !seen.has(m.id));
    p.known += page.length - unseen.length;
    const relevant = unseen.filter((m) => looksRelevant(m.subject, m.body));
    p.relevant += relevant.length;
    let limited = false;
    await pool(relevant, PARALLEL, async (m: Message) => {
      if (stop.current || limited) return;
      try {
        const { vessels, cargoes } = await extractEmail(m.subject, m.body);
        const e: StoredEmail = { id: m.id, received: m.received, from: m.from, subject: m.subject, webLink: m.webLink, vessels, cargoes };
        await store.put(e);
        setEmails((cur) => [...cur.filter((x) => x.id !== e.id), e]);
        p.found += vessels.length;
        p.cargoes += cargoes.length;
        if (live && (vessels.length || cargoes.length)) {
          setFresh((cur) => new Set([...cur, ...vessels.map((_, i) => `${m.id}:${i}`), ...cargoes.map((_, i) => `${m.id}:c${i}`)]));
        }
      } catch (err) {
        if (err instanceof SignInNeeded) {
          p.signIn = true;
          return;
        }
        if (err instanceof LimitError) {
          // Trial over or daily cap reached: stop, keep what we have.
          limited = true;
          setLimitHit(err.reason);
          setStatus(err.status);
          return;
        }
        p.failed.push({ subject: m.subject || "(no subject)", error: String((err as Error).message || err) });
      }
      p.done++;
    });
    return !limited;
  }

  async function scan() {
    if (busy.current) return;
    busy.current = true;
    stop.current = false;
    setRunning(true);
    setLimitHit(null);
    const p = newProgress();
    setProgress({ ...p });
    const bump = () => setProgress({ ...p, failed: [...p.failed] });
    const timer = setInterval(bump, 250);
    try {
      const until = new Date(to + "T00:00:00");
      until.setDate(until.getDate() + 1); // "to" date is inclusive
      for (const id of folderIds) {
        for await (const page of listMessages(id, new Date(from + "T00:00:00"), until)) {
          if (stop.current) break;
          if (!(await take(page, p, false))) {
            stop.current = true;
            setListening(false);
          }
          bump();
        }
        if (stop.current) break;
      }
    } catch (e) {
      if (e instanceof SignInNeeded) p.signIn = true;
      else p.failed.push({ subject: "Reading mailbox", error: String((e as Error).message || e) });
    } finally {
      clearInterval(timer);
      bump();
      busy.current = false;
      setRunning(false);
      if (!stop.current && !p.signIn && !listenDeclined.current) setOfferListen(true);
      fetchStatus().then(setStatus).catch(() => {});
    }
  }

  // Listening: check the chosen folders for new mail every minute while this tab is open, even in the background
  // (browsers slow background timers to once a minute, which is all this needs).
  useEffect(() => {
    if (!listening || !store || !folderIds.length) return;
    const ids = folderIds;
    let cancelled = false;
    // Catch up from the newest saved email (or the last hour), never further back than the keep window.
    const newest = emails.reduce((a, e) => (e.received > a ? e.received : a), "");
    const floor = Math.max(keepSince().getTime(), Date.now() - 3600e3);
    let since = new Date(newest ? Math.max(new Date(newest).getTime() - 5 * 60e3, keepSince().getTime()) : floor);

    // A held Web Lock tells Chrome and Edge this tab is doing work, so they're less inclined to freeze it.
    let release: () => void = () => {};
    navigator.locks?.request("mailai-listen", () => new Promise<void>((r) => (release = r))).catch(() => {});

    let lastStart = 0;
    async function check() {
      if (cancelled || busy.current) return;
      busy.current = true;
      lastStart = Date.now();
      stop.current = false;
      const started = new Date();
      const p = newProgress();
      try {
        let limited = false;
        for (const id of ids) {
          for await (const page of listMessages(id, since, new Date(Date.now() + 864e5))) {
            if (cancelled) break;
            if (!(await take(page, p, true))) {
              limited = true;
              setListening(false);
              break;
            }
          }
          if (cancelled || limited) break;
        }
        since = new Date(started.getTime() - 5 * 60e3); // overlap a little; already-seen emails are skipped for free
        setListenInfo((i) => ({ checked: started, found: i.found + p.found + p.cargoes, error: p.failed[0]?.error ?? "", signIn: p.signIn }));
        if (p.found || p.cargoes) fetchStatus().then(setStatus).catch(() => {});
      } catch (e) {
        const signIn = e instanceof SignInNeeded;
        setListenInfo((i) => ({ ...i, checked: started, error: signIn ? "" : String((e as Error).message || e), signIn }));
      } finally {
        busy.current = false;
      }
    }

    // Coming back to the tab: check now rather than at the next minute (a hidden tab may have missed one).
    const onVisible = () => document.visibilityState === "visible" && Date.now() - lastStart > 15e3 && check();
    document.addEventListener("visibilitychange", onVisible);

    check();
    const timer = setInterval(check, 60e3);
    return () => {
      cancelled = true;
      clearInterval(timer);
      document.removeEventListener("visibilitychange", onVisible);
      release();
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [listening, store, folderIds.join(",")]);

  // Forwarded emails (forward.ts): collect what the server found, now and every minute while the tab is open, save it
  // like any other email and have the server delete it. Notices (Gmail's confirmation code) stay until dismissed.
  const [forwardNotices, setForwardNotices] = useState<ForwardedItem[]>([]);
  useEffect(() => {
    if (!store) return;
    let cancelled = false;
    let collecting = false;
    async function collect() {
      if (cancelled || collecting) return;
      collecting = true;
      try {
        const items = await collectForwarded();
        const found = items.filter((i) => !i.notice);
        for (const i of found) {
          const e: StoredEmail = { id: forwardedId(i.id), received: i.received, from: i.from, subject: i.subject, webLink: "", vessels: i.vessels, cargoes: i.cargoes };
          await store!.put(e);
          setEmails((cur) => [...cur.filter((x) => x.id !== e.id), e]);
          if (e.vessels.length || i.cargoes.length) {
            setFresh((cur) => new Set([...cur, ...e.vessels.map((_, n) => `${e.id}:${n}`), ...i.cargoes.map((_, n) => `${e.id}:c${n}`)]));
          }
        }
        const notes = items.filter((i) => i.notice);
        if (notes.length) setForwardNotices((cur) => [...cur, ...notes.filter((n) => !cur.some((c) => c.id === n.id))]);
        if (found.length) {
          await ackForwarded(found.map((i) => i.id));
          fetchStatus().then(setStatus).catch(() => {});
        }
      } catch {
        // offline or signed out for a moment: try again next minute
      } finally {
        collecting = false;
      }
    }
    collect();
    const timer = setInterval(collect, 60e3);
    const onVisible = () => document.visibilityState === "visible" && collect();
    document.addEventListener("visibilitychange", onVisible);
    return () => {
      cancelled = true;
      clearInterval(timer);
      document.removeEventListener("visibilitychange", onVisible);
    };
  }, [store]);
  const dismissNotice = (id: number) => (setForwardNotices((cur) => cur.filter((n) => n.id !== id)), ackForwarded([id]).catch(() => {}));

  // While the tab is in the background, show the count of new rows in its title.
  const unseenCount = useRef(0);
  useEffect(() => {
    const reset = () => {
      if (document.visibilityState === "visible") {
        unseenCount.current = 0;
        document.title = "Mail AI";
      }
    };
    document.addEventListener("visibilitychange", reset);
    return () => document.removeEventListener("visibilitychange", reset);
  }, []);
  const prevFresh = useRef(0);
  useEffect(() => {
    if (fresh.size > prevFresh.current && document.visibilityState === "hidden") {
      unseenCount.current += fresh.size - prevFresh.current;
      document.title = `(${unseenCount.current}) Mail AI`;
    }
    prevFresh.current = fresh.size;
  }, [fresh]);

  const counts = useCounts(emails);

  // First visit: an optional walkthrough of the controls (table steps are skipped until there are rows).
  const tourSteps: TourStep[] = [
    {
      target: ".controls",
      title: "Choose what to read",
      body: (
        <p>
          Pick the <b>folders</b> your lists arrive in and a <b>From–To date range</b> (both days included), then <b>Extract</b>. Other emails are skipped and{" "}
          <b>don't count</b> towards your daily limit, shown on the right.
        </p>
      ),
    },
    {
      target: ".controls button.listen",
      title: "Listen for new emails",
      body: <p>Leave the tab open and Mail AI checks your folders <b>every minute</b>, even in the background, <b>highlighting new rows</b> as they arrive.</p>,
    },
    {
      target: ".add-own",
      title: "Emails from elsewhere",
      body: <p>Got a list <b>sent privately</b> or to another inbox? <b>Copy and paste</b> it here or <b>drop the file</b>, and it joins your tables and matches.</p>,
    },
    ...tableSteps(),
    {
      target: ".db-line",
      title: "Saved in this browser",
      body: <p>Results stay <b>in this browser only</b>, never on our servers. Choose <b>how long to keep them</b>, or clear them.</p>,
    },
  ];
  const { tour } = useTour("workspace", tourSteps, !!folders && !!store, "reading your inbox, Matches and the tables");

  if (folderErr) return <p className="center">Couldn't read your mail folders: {folderErr}</p>;

  const folderName = folderNames(folders, folderIds);
  const expired = status?.plan === "expired";
  const zoneProps: ZoneProps = { zonesReady, zoneVersion, onPortZone: () => setZoneVersion((v) => v + 1), rowZones, setRowZones, fresh, accountId };

  return (
    <main className="work">
      <section className="controls">
        <FolderPicker
          folders={folders} value={folderIds} disabled={running || listening}
          onChange={(ids) => (setFolderIds(ids), saveFolders(accountId, ids))}
        />
        <label>
          From
          <input type="date" value={from} min={day(keepSince(keep))} max={to} onChange={(e) => setFrom(e.target.value)} disabled={running} />
        </label>
        <label>
          To
          <input type="date" value={to} min={from} onChange={(e) => setTo(e.target.value)} disabled={running} />
        </label>
        {running ? (
          <button onClick={() => (stop.current = true)}>Stop</button>
        ) : (
          <button className="primary" onClick={scan} disabled={!folderIds.length || !from || !to || !store || expired}>
            Extract from emails
          </button>
        )}
        <button
          className={listening ? "listen on" : "listen"} aria-pressed={listening}
          onClick={() => (setListening((l) => !l), setOfferListen(false), setListenInfo({ checked: null, found: 0, error: "", signIn: false }))}
          disabled={!folderIds.length || !store || expired}
          title="Check for new emails every minute while this tab is open"
        >
          {listening ? <><Ping /> Listening</> : "Listen for new emails"}
        </button>
        {status && <PlanLine s={status} onUpgrade={() => setShowPlans(true)} />}
      </section>

      {listening && (
        <p className="listening muted small" aria-live="polite">
          Checking {folderName} every minute.
          {listenInfo.checked && <> Last checked {listenInfo.checked.toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit" })}.</>}
          {listenInfo.signIn ? (
            <>
              <span className="error"> Your Microsoft sign-in needs renewing.</span>{" "}
              <button className="link" onClick={() => renewSignIn()}>Sign in again</button>
            </>
          ) : listenInfo.error && <span className="error"> Last check had a problem: {listenInfo.error}</span>}
        </p>
      )}

      {notice === "paid" && status && status.pro_source === "stripe" && (
        <p className="notice ok">
          Thank you for subscribing to {PLAN_INFO[status.plan as keyof typeof PLAN_INFO]?.name ?? status.plan}! A receipt is on its way to your inbox.
          <button className="link" onClick={() => setNotice(null)}>Dismiss</button>
        </p>
      )}
      {expired && status && <Paywall s={status} onUnlocked={setStatus} />}
      {showPlans && status && !expired && (
        <Plans status={status} onPaid={(s) => (setStatus(s), setShowPlans(false), setNotice("paid"))} onClose={() => setShowPlans(false)} />
      )}
      {limitHit === "daily_cap" && status && (
        <p className="notice">
          You've reached today's limit of {status.daily_cap.toLocaleString()} emails. Results so far are shown below.
          Your limit will reset at midnight UTC.
        </p>
      )}

      {progress && <ScanStatus p={progress} running={running} />}

      {progress && !running && counts.vessels + counts.cargoes === 0 && progress.checked > 0 && (
        <section className="empty">
          <Wake />
          <p>No positions or cargo orders found in {progress.relevant ? `${progress.relevant} emails` : `${progress.checked} emails`}.</p>
          <p className="muted small">Try a wider date range or more folders.</p>
        </section>
      )}

      {forwardNotices.map((n) => (
        <div className="notice forward-notice" key={n.id}>
          <p><b>{n.from === "Gmail" ? "Gmail sent a forwarding confirmation" : "About a forwarded email"}</b>{n.subject ? `: ${n.subject}` : ""}</p>
          <pre>{n.notice}</pre>
          <button className="link" onClick={() => dismissNotice(n.id)}>Dismiss</button>
        </div>
      ))}

      <AddEmails
        store={store} disabled={expired}
        onSaved={(e) => setEmails((cur) => [...cur.filter((x) => x.id !== e.id), e])}
        onLimit={(err) => (setLimitHit(err.reason), setStatus(err.status))}
      >
        <ForwardAddress />
      </AddEmails>

      <Results
        emails={emails}
        zoneProps={zoneProps}
        footer={
          <p className="db-line muted small">
            Saved in this browser for
            <select value={keep} onChange={(e) => changeKeep(Number(e.target.value))} aria-label="Keep saved rows for">
              {KEEP_OPTIONS.map((d) => <option key={d} value={d}>{d} days</option>)}
            </select>
            .
            <ClearButton onClear={clearAll} />
          </p>
        }
      />

      <p className="disclaimer">
        Mail AI can make mistakes. Check important details against the original email.
      </p>
      {offerListen && !listening && !running && !expired && limitHit !== "daily_cap" && (
        <div className="listen-offer" role="dialog" aria-label="Listen for new emails">
          <p><b>Extraction finished.</b> Keep checking {folderName} for new emails? Mail AI looks every minute while this tab is open, and highlights new rows.</p>
          <div className="tour-actions">
            <button className="link" onClick={() => ((listenDeclined.current = true), setOfferListen(false))}>No thanks</button>
            <button className="primary" onClick={() => (setOfferListen(false), setListenInfo({ checked: null, found: 0, error: "", signIn: false }), setListening(true))}>
              Listen for new emails
            </button>
          </div>
        </div>
      )}
      {tour}
    </main>
  );
}

const newProgress = (): Progress => ({ checked: 0, known: 0, relevant: 0, done: 0, found: 0, cargoes: 0, failed: [], signIn: false });

function ScanStatus({ p, running }: { p: Progress; running: boolean }) {
  const pct = p.relevant ? Math.round((100 * p.done) / p.relevant) : running ? 0 : 100;
  const plural = (n: number, one: string, many = `${one}s`) => `${n.toLocaleString()} ${n === 1 ? one : many}`;
  return (
    <section className="status" aria-live="polite">
      <div className="meter"><div style={{ width: `${pct}%` }} /></div>
      <p>
        {running ? (
          <>
            <Ping /> Extracting {p.done.toLocaleString()} of {plural(p.relevant, "email")}
            <span className="muted"> · {plural(p.checked, "email")} checked</span>
          </>
        ) : (
          <>
            {plural(p.found, "new position")} and {plural(p.cargoes, "cargo order")} from {plural(p.relevant, "email")}.
            <span className="muted">
              {" "}{plural(p.checked, "email")} checked
              {p.known > 0 && <>; {p.known.toLocaleString()} already saved</>}.
            </span>
          </>
        )}
        {p.failed.length > 0 && <span className="error"> {plural(p.failed.length, "email")} couldn't be read.</span>}
        {p.signIn && (
          <>
            <span className="error"> Your Microsoft sign-in needs renewing.</span>{" "}
            <button className="link" onClick={() => renewSignIn()}>Sign in again</button>
          </>
        )}
      </p>
      {p.failed.length > 0 && (
        <details>
          <summary>Show which</summary>
          <ul>{p.failed.map((f, i) => <li key={i}>{f.subject}: {f.error}</li>)}</ul>
        </details>
      )}
      {!running && p.checked === 0 && <p className="muted">No emails in those folders and dates.</p>}
    </section>
  );
}

function PlanLine({ s, onUpgrade }: { s: Status; onUpgrade: () => void }) {
  const usage = `${s.used_today.toLocaleString()} / ${s.daily_cap.toLocaleString()} today`;
  const paid = s.plan === "starter" || s.plan === "pro" || s.plan === "max";
  return (
    <div className="plan" title="Emails extracted today (UTC). Emails that aren't position lists or cargo orders are skipped and don't count.">
      {paid && (
        <>
          <span className="badge pro">{PLAN_INFO[s.plan as keyof typeof PLAN_INFO].name}</span>
          <span className="muted">{usage}</span>
          {s.cancel_at_end && s.pro_until && <span className="muted">ends {new Date(s.pro_until).toLocaleDateString()}</span>}
          {s.can_manage ? (
            <button className="link" onClick={() => openBillingPortal()}>Manage</button>
          ) : (
            s.plan !== "max" && <button className="link" onClick={onUpgrade}>Upgrade</button>
          )}
        </>
      )}
      {s.plan === "trial" && (
        <>
          <span className="badge">Trial · {s.trial_days_left} {s.trial_days_left === 1 ? "day" : "days"} left</span>
          <span className="muted">{usage}</span>
          <button className="link" onClick={onUpgrade}>Upgrade</button>
        </>
      )}
      {s.plan === "expired" && <span className="badge off">Trial ended</span>}
    </div>
  );
}

function Paywall({ s, onUnlocked }: { s: Status; onUnlocked: (s: Status) => void }) {
  return (
    <section className="paywall">
      <h2>Your free trial has ended</h2>
      <p>Pick a plan to keep extracting positions.</p>
      <Plans status={s} onPaid={onUnlocked} />
    </section>
  );
}
