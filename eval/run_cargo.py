"""Score cargo-order extraction from the /v2/extract endpoint against an answer key.

usage: python eval/run_cargo.py <base_url> <samples_dir> <expected.json> [--runs N] [--detail] [--save out.json]
e.g.   python eval/run_cargo.py http://127.0.0.1:8787 C:/dev/mailai-samples/cargo C:/dev/mailai-samples/cargo/expected.json

Samples and the answer key live outside the repo (they are real emails). The key maps a unique substring of each
.eml file name to its orders: kind, cargo (any keyword), qty (max, thousands of tonnes), load / disch (any keyword),
laycan (all tokens). A null field is not checked. An order counts as found when its load and discharge match;
"fully correct" also needs kind, cargo, quantity and laycan right.
Token: MAILAI_APP_TOKEN, else MAILAI_APP_SECRET from proxy/.dev.vars. Never printed.
"""
import sys, os, re, json, time, html, email, pathlib, statistics, concurrent.futures as cf
from email import policy
import requests

ROOT = pathlib.Path(__file__).resolve().parent.parent
FIELDS = ("kind", "cargo", "qty", "load", "disch", "laycan")


def token():
    if os.environ.get("MAILAI_APP_TOKEN"):
        return os.environ["MAILAI_APP_TOKEN"]
    m = re.search(r'^MAILAI_APP_SECRET\s*=\s*"?([^"\r\n]+)', (ROOT / "proxy" / ".dev.vars").read_text(), re.M)
    return m.group(1)


def text_of(p):
    """Subject + plain-text body, falling back to the HTML part when the plain one is empty (as Outlook gives us)."""
    m = email.message_from_bytes(p.read_bytes(), policy=policy.default)
    part = m.get_body(("plain", "html"))
    body = part.get_content() if part else ""
    if not body.strip():
        part = m.get_body(("html",))
        body = part.get_content() if part else ""
    if part is not None and part.get_content_type() == "text/html":
        body = re.sub(r"(?is)<(script|style).*?</\1>", "", body)
        body = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>", "\n", body)
        body = html.unescape(re.sub(r"<[^>]+>", " ", body))
    return str(m["subject"] or ""), body


def norm(s):
    return " ".join(re.sub(r"[^A-Z0-9]", " ", str(s or "").upper()).split())


def has_any(value, words):
    v = f" {norm(value)} "
    return any(f" {norm(w)} " in v or norm(w) in v.replace(" ", "") for w in words)


def check(e, g):
    ok = {}
    ok["kind"] = g["kind"] == e["kind"]
    ok["cargo"] = e["cargo"] is None or has_any(g.get("cargo"), e["cargo"])
    ok["qty"] = e["qty"] is None or (g.get("qty_max_k") is not None and abs(g["qty_max_k"] - e["qty"]) <= 0.5)
    ok["load"] = e["load"] is None or has_any(g.get("load_location"), e["load"])
    ok["disch"] = e["disch"] is None or has_any(g.get("discharge_location"), e["disch"])
    lay = f" {norm(g.get('laycan'))} "
    ok["laycan"] = e["laycan"] is None or all(f" {norm(t)} " in lay for t in e["laycan"])
    return ok


def score(expected, results):
    found = correct = total = extra = 0
    misses = {f: 0 for f in FIELDS}
    lines = []
    for r in results:
        key = next((k for k in expected if not k.startswith("_") and k in r["file"]), None)
        exp = expected.get(key, []) if key else []
        got = list(r["cargoes"])
        for e in exp:
            total += 1
            # best unmatched candidate whose route matches
            cands = [(sum(c.values()), i, c) for i, g in enumerate(got) if (c := check(e, g))["load"] and c["disch"]]
            if not cands:
                lines.append(f"  MISSING {r['file'][:45]}: {e['cargo']} {e['load']} -> {e['disch']}")
                continue
            _, i, c = max(cands, key=lambda t: t[0])
            g = got.pop(i)
            found += 1
            if all(c.values()):
                correct += 1
            else:
                bad = [f for f in FIELDS if not c[f]]
                for f in bad:
                    misses[f] += 1
                lines.append(f"  FIX {r['file'][:45]}: {', '.join(bad)}  got {json.dumps({k: g.get(k) for k in ('kind', 'cargo', 'qty_max_k', 'load_location', 'discharge_location', 'laycan')}, ensure_ascii=False)}")
        for g in got:
            extra += 1
            lines.append(f"  EXTRA {r['file'][:45]}: {g.get('kind')} {g.get('cargo')} {g.get('load_location')} -> {g.get('discharge_location')}")
    wrong = ", ".join(f"{f} {n}" for f, n in misses.items() if n)
    return f"found {found}/{total}, fully correct {correct}/{total}, extra {extra}" + (f"  (wrong: {wrong})" if wrong else ""), lines


def main():
    args = sys.argv[1:]
    opts = {}
    for flag in ("--runs", "--save"):
        if flag in args:
            i = args.index(flag); opts[flag] = args[i + 1]; del args[i:i + 2]
    detail = "--detail" in args
    args = [a for a in args if a != "--detail"]
    base, samples, expected_path = args[0].rstrip("/"), pathlib.Path(args[1]), args[2]
    expected = json.load(open(expected_path, encoding="utf-8"))
    tok = token()
    files = sorted(samples.glob("*.eml"))

    def one(p):
        subject, body = text_of(p)
        t = time.perf_counter()
        r = requests.post(f"{base}/v2/extract", json={"subject": subject, "body": body},
                          headers={"X-App-Token": tok}, timeout=(10, 90))
        out = {"file": p.name, "seconds": round(time.perf_counter() - t, 2), "status": r.status_code}
        if r.ok:
            j = r.json()
            out["cargoes"], out["vessels"] = j.get("cargoes", []), j.get("vessels", [])
        else:
            out["cargoes"], out["vessels"], out["error"] = [], [], r.text[:200]
        return out

    for run in range(1, int(opts.get("--runs", 1)) + 1):
        t0 = time.perf_counter()
        with cf.ThreadPoolExecutor(8) as ex:
            res = list(ex.map(one, files))
        summary, lines = score(expected, res)
        secs = [r["seconds"] for r in res]
        errs = [r for r in res if "error" in r]
        print(f"run {run}: {summary}  |  p50 {statistics.median(secs):.1f}s  wall {time.perf_counter() - t0:.1f}s"
              + (f"  ERRORS {len(errs)}" if errs else ""))
        for r in errs:
            print("   ", r["status"], r["file"][:40], r["error"])
        for l in lines:
            if detail or not l.startswith("  FIX"):
                print(l)
        if "--save" in opts:
            pathlib.Path(opts["--save"]).write_text(json.dumps(res, indent=1, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
