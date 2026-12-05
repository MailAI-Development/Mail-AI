/**
 * Vessel-position and cargo-order extraction (used by POST /v2/extract).
 *
 * Pipeline: trim boilerplate -> one OpenAI call with a strict JSON schema -> deterministic cleanup.
 * Vessels and cargoes come out of the same call, so an email costs one call whichever it holds.
 * Tuned against the eval set in eval/ (see eval/README.md); change the prompt or trimming here,
 * then re-run the eval before deploying.
 */

export const SYSTEM_PROMPT = `You extract two things from dry-bulk shipbroking emails: OPEN vessel positions and CARGO orders. Return JSON only.

Output: {"vessels": [...], "cargoes": [...]}. Either list may be empty; most emails hold only one kind.

VESSELS: {"name", "dwt_k", "built", "open_location", "open_country", "open_date"}
Rules:
- Include every vessel offered as open/available (tonnage lists, "open", "O/A", "ARD", "ETA", ex-shipyard deliveries, newbuildings/TBN).
- EXCLUDE: vessels marked FIXED/fixed/clean fixed/subs; cargo orders and tonnage requirements (the ship size they want, e.g. "SMX/UMX", is not a vessel); names that only appear in signatures, PIC lists or contact details.
- One entry per open position. A vessel's particulars/description section is NOT a separate vessel: merge it into that vessel's entry.
- If the same vessel is genuinely offered with two different open positions (different ports in different sections), output both.
- If a vessel's only position is "PASS/PASSING X <date>", that IS its open position. But a passing point or ETA listed AFTER the vessel's open port is itinerary, not a second position.
- A newbuilding/TBN offered as "TBN - MV A or MV B" is ONE vessel: use the TBN name as written in the summary list.
- The subject line is part of the email and may hold the only position details.
- Vessel details are often split: a summary line near the top (name, DWT, open port, date) and a "vessel particulars"/description section further down (build year, exact DWT). Combine them.
- name: vessel name only, uppercase, no "MV", no notes in brackets (e.g. "XIN HAI TONG 35", not "XIN HAI TONG 35 (SCRUBBER FITTED)").
- dwt_k: summer deadweight in thousands, rounded to nearest integer (56,669 -> 57). null if not stated.
- built: 4-digit build/delivery year of the VESSEL. Never use a date from the open position or the email date. null if not stated anywhere.
- open_location: the port (or region code like CJK/ECI if no port), uppercase, no country, no "OPEN"/"AT" prefix. Correct obvious misspellings.
- open_country: ISO 3166-1 alpha-2 code of the open port's country (e.g. "UA" for ODESSA, "MX" for MANZANILLO, MEXICO). Use the country written in the email; if none is written, give it only when the port name clearly identifies one country. null if unsure or if open_location is a region.
- open_date: day/range + 3-letter month, no year, e.g. "25 MAR", "26-27 MAR", "30 MAR-1 APR", "EARLY APR". Use the vessel's open/delivery date, not ETA at a later port.
- Never guess. Use null when a value is not in the email.

CARGOES: orders where a charterer (or a broker for one) is looking for a ship. {"kind", "account", "cargo", "qty_min_k",
"qty_max_k", "tolerance", "load_location", "load_country", "discharge_location", "discharge_country", "laycan", "vessel",
"duration", "rates", "commission", "notes"}
Rules:
- One entry per distinct order. An email may hold several (AA/BB, numbered, split by +++ or dashes, several A/C sections): output every one.
- NOT cargo orders: open vessel positions, fixtures or "fixed" reports, market commentary, requests to be added to mailing lists.
- kind: "voyage" when a cargo is carried port to port (quantity, load/discharge ports, rates). "time_charter" when a ship is hired on time: trip time charter (TCT, "1 TCT via ..."), period, or with delivery (DEL/DELY) and redelivery (REDEL).
- account: the charterer after A/C, ACC, ACCT or "for account" (e.g. "CASILLO", "ED&F MAN SUGAR", "FCC"), uppercase. Not the broker who sent the email. When one account heads several orders, repeat it on each. null if not stated.
- cargo: the commodity, uppercase and short: "ROCK PHOSPHATE", "BAGGED RICE", "WHEAT", "CORN / SBM". Expand abbreviations (R.PHOS -> ROCK PHOSPHATE, FERTS/FERST -> FERTILIZERS, WHT -> WHEAT; keep SBM). For a time charter, the cargo or trade if stated ("GRAINS", "STEELS", "COAL"; "HARMLESS CARGO INT COAL" -> "COAL"), else null. Never a ship size, type or description (HDY, SMX, UMX, PMX, "SDBC LARGE HANDYSIZE" belong in vessel).
- Route lines: "X / Y", "X - Y", "X TO Y" or "EX X / Y" mean load X, discharge Y: "SCHINA/HALDIA OR MADAGASCAR" -> load "SOUTH CHINA", discharge "HALDIA / MADAGASCAR"; "upriver+bb or neco/yanbu" -> load "UPRIVER / BAHIA BLANCA / NECOCHEA", discharge "YANBU"; "Mobile / Ijmuiden" -> load "MOBILE", discharge "IJMUIDEN". Never put both ends of a route in load_location.
- Time charters: load_location is the DELIVERY (DEL, DELY, DLV, "to make X") and discharge_location the REDELIVERY (REDEL, REDELY, RDLV; "WW" -> "WORLDWIDE"). A DELY or REDEL line is one place even with a slash in it: "DELY WMED / S.CONT RANGE" is the delivery "WMED / S.CONT RANGE", not a route. A "via X" area is where it loads, not the delivery: use it as load_location only when no delivery is given, otherwise put "VIA X" in notes. With no REDEL but a trade "X TO Y" (e.g. "CIS COAL TO INDIA - SEASIA"), discharge_location is Y.
- qty_min_k, qty_max_k: quantity in thousands of metric tonnes, before any tolerance. "30-32,000 MTS" -> 30, 32. "50.000 TS 10%" -> 50, 50. "30/10 MTS" (30,000 10% more or less) -> 30, 30. "20/55,000 MT" -> 20, 55. "25K-73K" -> 25, 73. "70KT" -> 70, 70. Decimals allowed (8.5). null if not stated (usual for time charters).
- tolerance: e.g. "10% MOLOO", "+/-10%", "10% MORE", "+/-5%". null if none.
- load_location: voyage: load port(s); time charter: delivery place. Uppercase, without country names or berth counts (drop "1SP 1SB", "DELY", "DEL", "APS", "AFSPS"). Alternatives or rotations joined with " / " ("RIZHAO / QINGDAO / NINGBO"). A region or range as written if no port ("UPRIVER", "WMED", "CJK", "BLACK SEA", "NORTH CHINA").
- load_country: ISO 3166-1 alpha-2 code of the load/delivery place when it is in one country (also for a country written as the place, e.g. "ALGERIA" -> "DZ", "UPRIVER" -> "AR"). null for regions spanning several countries.
- discharge_location, discharge_country: the same for the discharge port(s) or the redelivery place.
- laycan: day/range + 3-letter month (DEC, never DECEMBER), no year, no leading zeros: "1-10 DEC", "15-25 DEC", "MID DEC", "2ND HALF DEC", "END DEC-EARLY JAN", "4 DEC ONWARDS", or "SPOT", "PROMPT", "SPOT-5 DEC".
- vessel: the ship wanted, short: size/type, gear, age and fittings ("SUPRAMAX / ULTRAMAX, GEARED, MAX 20 YRS", "MAX 80K DWT", "11-18K DWT, BOX, GEARED"). null if none.
- duration: time charters only: "50-55 DAYS", "5-8 MONTHS UP TO 2 YEARS", "11-13 MONTHS". null otherwise.
- rates: voyage load/discharge rates, compact: "10,000 FHEX EIU / 15,000 C", "SCALE / 4,000 SSHEX". Terse forms are rates too, never vessel: "10X/8X", "8SC / 4SX", "25SC/20SC", "8X SATPMSHEX / 5K FRIPMSHX", "5000/4000X BE". null if none.
- commission: total commission, compact: "3.75% ADCOM", "2.5% TTL", "3.75% + 1.25%". null if none.
- notes: other conditions that matter for choosing a ship, a few words: draft, beam or LOA limits, routing, freight idea. null if none. Never put the quantity in notes: a stated tonnage always goes in qty_min_k / qty_max_k, even in a part-cargo or multi-grade order (use the total).
- Never guess. Use null when a value is not in the email.`;

const nullable = (t) => ({ type: [t, "null"] });
const CARGO_FIELDS = [
  "kind", "account", "cargo", "qty_min_k", "qty_max_k", "tolerance", "load_location", "load_country",
  "discharge_location", "discharge_country", "laycan", "vessel", "duration", "rates", "commission", "notes",
];
export const RESPONSE_FORMAT = {
  type: "json_schema",
  json_schema: {
    name: "vessels",
    strict: true,
    schema: {
      type: "object",
      additionalProperties: false,
      required: ["vessels", "cargoes"],
      properties: {
        vessels: {
          type: "array",
          items: {
            type: "object",
            additionalProperties: false,
            required: ["name", "dwt_k", "built", "open_location", "open_country", "open_date"],
            properties: {
              name: { type: "string" },
              dwt_k: nullable("integer"),
              built: nullable("integer"),
              open_location: nullable("string"),
              open_country: nullable("string"),
              open_date: nullable("string"),
            },
          },
        },
        cargoes: {
          type: "array",
          items: {
            type: "object",
            additionalProperties: false,
            required: CARGO_FIELDS,
            properties: {
              kind: { type: "string", enum: ["voyage", "time_charter"] },
              ...Object.fromEntries(CARGO_FIELDS.slice(1).map((k) => [k, nullable(k.endsWith("_k") ? "number" : "string")])),
            },
          },
        },
      },
    },
  },
};

// Lines that never carry name/DWT/built/open/date. Dropping them cuts ~40% of tokens.
const NOISE = new RegExp(
  "(bimco|iso[\\s-]*f?-?8217|marpol|sulphur content|liberty (of|to) us|good weather|beaufort|douglas sea|" +
    "mixing of bunkers|bunker (quality|spec|saving)|allowance of|knots?\\b.*\\b(lsfo|vlsfo|ifo|mgo|hsfo)|" +
    "\\b(idle|working|work)\\b.*\\bmt\\b|consum|ballast(ing)?/|hatch (size|cover)|tank top|grain capacity|bale|" +
    // "(?!…)": a route like "Mobile / Ijmuiden" is not a phone line
    "^\\s*(mob|mobile|tel|fax|skype|wechat|whatsapp|e-?mail|teams|msn|qq|dir)\\b(?!\\s*\\/\\s*[a-z])|mailto:|\\[cid:|https?://|" +
    "^\\s*no\\.?\\s*\\d\\s*[:)]|^\\s*h\\.?c\\.?\\s*\\d|^\\s*\\d-\\s*[\\d.]+\\s*x\\s*\\d|you don't often get email)", // hatch rows "1- 17.22 X 18.6", not dates "7-15 dec"
  "i",
);
// ...unless the line mentions something we need.
const KEEP = /\b(m\.?v\.?|dwt|dwat|built|blt|build|delivery|open|o\/a|ard|eta|pass|fixed)\b|\d{2,3}\s*k\b/i;

export function trimBody(body) {
  return body
    .split(/\r?\n/)
    .map((l) => l.trimEnd())
    .filter((l) => l.trim() && (KEEP.test(l) || !NOISE.test(l)))
    .join("\n");
}

// A "name" that is only size classes ("SMX/UMX", "HANDY / HANDYMAX") is a cargo order's requirement, not a ship.
const SIZE = "(HANDY(SIZE|MAX)?|HDY|HMAX|HMX|SMX|SUPRA(MAX)?|UMX|ULTRA(MAX)?|PMX|PANAMAX|KMX|KAMSARMAX|CAPE(SIZE)?|MINI ?CAPE|LME|POST ?PANAMAX)";
const SIZE_ONLY = new RegExp(`^${SIZE}([\\s/,&-]+(OR\\s+)?${SIZE})*$`);

function cleanName(n) {
  n = (n || "").toUpperCase();
  n = n.replace(/\(.*?\)/g, " ");
  n = n.replace(/^\s*M\s*[./]?\s*V\s*[./]?\s+/, "");
  n = n.replace(/\b\d{2,3}(\.\d)?\s*K\b.*$/, ""); // trailing "57K/2012" etc.
  return n.replace(/"/g, " ").split(/\s+/).filter(Boolean).join(" ") || null;
}

function cleanDate(d) {
  if (!d) return null;
  d = d.toUpperCase().replace(/\b(ON\/ABOUT|ON\/ABT|O\/A|ABOUT|ABT|ARD|AROUND)\b/g, " ");
  d = d.replace(/(\d+)(ST|ND|RD|TH)\b/g, "$1").replace(/\s+TO\s+/g, "-");
  d = d.replace(/\s*[-–~]\s*/g, "-").replace(/\s+/g, " ").trim();
  return d.replace(/^(\d+) ([A-Z]{3})-(\d+) \2$/, "$1-$3 $2") || null; // "25 MAR-30 MAR" -> "25-30 MAR"
}

/** Normalise model output and collapse duplicates (same name + same/missing open port). */
export function cleanVessels(vessels) {
  const out = [];
  for (const raw of Array.isArray(vessels) ? vessels : []) {
    const v = {
      name: cleanName(raw.name),
      dwt_k: Number.isFinite(raw.dwt_k) ? raw.dwt_k : null,
      built: Number.isInteger(raw.built) && raw.built >= 1950 && raw.built <= 2100 ? raw.built : null,
      open_location: raw.open_location ? String(raw.open_location).toUpperCase().trim() || null : null,
      open_country: /^[A-Z]{2}$/.test(String(raw.open_country ?? "").trim().toUpperCase())
        ? String(raw.open_country).trim().toUpperCase()
        : null,
      open_date: cleanDate(raw.open_date),
    };
    if (!v.name || SIZE_ONLY.test(v.name)) continue;
    if (v.dwt_k !== null && v.dwt_k >= 1000) v.dwt_k = Math.round(v.dwt_k / 1000); // tonnes, not K
    // Particulars header like "AMOYSAILING TBN-MV AMOY GALAXY OR MV AMOY APOLLO" -> the TBN entry
    const head = v.name.split(/\s*-\s*MV\b|\s+OR\s+/)[0].trim();
    if (head !== v.name && out.some((o) => o.name === head)) v.name = head;

    const twin = out.find(
      (o) => o.name === v.name && (!o.open_location || !v.open_location || o.open_location === v.open_location),
    );
    if (twin) {
      for (const k of Object.keys(v)) if (twin[k] == null && v[k] != null) twin[k] = v[k];
    } else {
      out.push(v);
    }
  }
  return out;
}

const upper = (s) => {
  const t = typeof s === "string" ? s.toUpperCase().replace(/\s+/g, " ").trim() : "";
  return t || null;
};
const iso = (s) => (/^[A-Z]{2}$/.test(String(s ?? "").trim().toUpperCase()) ? String(s).trim().toUpperCase() : null);
const kt = (n) => (Number.isFinite(n) && n > 0 ? (n >= 1000 ? Math.round(n / 100) / 10 : n) : null); // tonnes -> K

const MONTH_NAMES = /\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[A-Z]*\b/g;
/** "03/09 DECEMBER" -> "3-9 DEC", "END DECEMBER / EARLY JANUARY" -> "END DEC-EARLY JAN". */
function cleanLaycan(s) {
  if (typeof s !== "string") return null;
  s = s.toUpperCase().replace(MONTH_NAMES, "$1").replace(/\b20\d{2}\b/g, " ");
  s = s.replace(/(\d)\s*\/\s*(\d)/g, "$1-$2").replace(/\s+\/\s+/g, "-").replace(/\b0(\d)\b/g, "$1");
  return cleanDate(s);
}

// A tonnage the model left in notes ("PART CARGO 12,000 MT", "ABT 25K MTS"): never DWT, which is a ship size.
const TONS = String.raw`(\d{1,3}(?:[.,]\d{3})+|\d+(?:\.\d+)?\s*K)`;
const QTY_IN_NOTES = new RegExp(String.raw`\b${TONS}(?:\s*[-/]\s*${TONS})?\s*(?:MTS?|M/T|TONS?|TONNES?)\b`);
const tonnes = (s) => (/K$/.test(s.trim()) ? parseFloat(s) * 1000 : Number(s.replace(/[.,]/g, "")));

/** Normalise cargo orders and drop exact repeats within one email. */
export function cleanCargoes(cargoes) {
  const out = [];
  const keyOf = (c) => [c.kind, c.cargo, c.load_location, c.discharge_location, c.laycan, c.qty_max_k].join("|");
  for (const raw of Array.isArray(cargoes) ? cargoes : []) {
    const c = {
      kind: raw.kind === "time_charter" ? "time_charter" : "voyage",
      account: upper(raw.account),
      cargo: upper(raw.cargo),
      qty_min_k: kt(raw.qty_min_k),
      qty_max_k: kt(raw.qty_max_k),
      tolerance: upper(raw.tolerance),
      load_location: upper(raw.load_location),
      load_country: iso(raw.load_country),
      discharge_location: upper(raw.discharge_location),
      discharge_country: iso(raw.discharge_country),
      laycan: cleanLaycan(raw.laycan),
      vessel: upper(raw.vessel),
      duration: upper(raw.duration),
      rates: upper(raw.rates),
      commission: upper(raw.commission),
      notes: upper(raw.notes),
    };
    if (c.kind === "voyage" && c.qty_max_k == null && c.qty_min_k == null && c.notes) {
      const m = c.notes.match(QTY_IN_NOTES);
      if (m) [c.qty_min_k, c.qty_max_k] = [kt(tonnes(m[1])), m[2] ? kt(tonnes(m[2])) : null];
    }
    c.qty_min_k ??= c.qty_max_k;
    c.qty_max_k ??= c.qty_min_k;
    if (c.qty_min_k > c.qty_max_k) [c.qty_min_k, c.qty_max_k] = [c.qty_max_k, c.qty_min_k];
    if (!c.cargo && !c.load_location && !c.discharge_location && !c.vessel) continue; // nothing to show
    if (!out.some((o) => keyOf(o) === keyOf(c))) out.push(c);
  }
  return out;
}
