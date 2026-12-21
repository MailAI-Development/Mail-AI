/**
 * The sample in drag-in mode: three made-up but realistic broker emails (a messy tonnage list, a cargo order email
 * and an update), with what Mail AI pulls out of them. The results are written here rather than extracted live,
 * so the sample shows in an instant, works offline and never uses the free allowance.
 * Dates are relative to today, so the sample never looks stale. Keep the emails and their results in step.
 */
import type { Cargo, Vessel } from "./extract";
import type { StoredEmail } from "./store";

const MON = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"];
const title = (m: string) => m[0] + m.slice(1).toLowerCase();

/** A day `n` days from now. */
function day(n: number) {
  const d = new Date();
  d.setDate(d.getDate() + n);
  return { d: d.getDate(), m: MON[d.getMonth()] };
}
/** "22 DEC" */
const one = (n: number) => `${day(n).d} ${day(n).m}`;
/** "22-24 DEC", or "30 DEC-1 JAN" across a month end: how Mail AI writes dates. */
function range(a: number, b: number) {
  const x = day(a), y = day(b);
  return x.m === y.m ? `${x.d}-${y.d} ${x.m}` : `${x.d} ${x.m}-${y.d} ${y.m}`;
}
/** Brokers' own spellings: "22/24 Dec", "26th Dec". */
const slash = (a: number, b: number) => (day(a).m === day(b).m ? `${day(a).d}/${day(b).d} ${title(day(a).m)}` : `${day(a).d} ${title(day(a).m)}/${day(b).d} ${title(day(b).m)}`);
const nth = (n: number) => {
  const d = day(n).d;
  const s = d % 10 === 1 && d !== 11 ? "st" : d % 10 === 2 && d !== 12 ? "nd" : d % 10 === 3 && d !== 13 ? "rd" : "th";
  return `${d}${s} ${title(day(n).m)}`;
};

const ago = (hours: number) => new Date(Date.now() - hours * 3600e3).toISOString();

type Sample = Omit<StoredEmail, "webLink"> & { body: string };

const v = (name: string, dwt_k: number | null, built: number | null, open_location: string, open_country: string, open_date: string): Vessel =>
  ({ name, dwt_k, built, open_location, open_country, open_date });

const cargo = (c: Partial<Cargo> & Pick<Cargo, "kind">): Cargo => ({
  account: null, cargo: null, qty_min_k: null, qty_max_k: null, tolerance: null, load_location: null, load_country: null,
  discharge_location: null, discharge_country: null, laycan: null, vessel: null, duration: null, rates: null, commission: null, notes: null,
  ...c,
});

function build(): Sample[] {
  return [
    {
      id: "sample-1", received: ago(26), from: "Harbourview Chartering (sample)",
      subject: "OPEN TONNAGE // SUPRA-ULTRA + HANDIES // pls see",
      body: `Good morning all,

Pls find below our open tonnage, all firm for your cargoes:

SUPRAS / ULTRAS
===============
M/V AURORA KESTREL  - 63,412 dwt  blt 2019 jpn  -  open Singapore ${slash(2, 4)}
mv "SILVER MERIDIAN" 57.8k/2012 - opn Port Klang abt ${one(3).toLowerCase()} (geared 4x30t, grabs fitted)
MV NORTHWIND BAY 61k dwt 2016 // open Qingdao ${nth(6)}
MV PACIFIC LANTERN 58K/2013 - FIXED, pls delete
BALTIC SWIFT - 56,300mt dwt - built 2010 - open Hamburg ${slash(8, 10)}

HANDIES
=======
1. TIDAL GRACE (38,200/2015) open Paranagua, Brazil ${range(8, 10).toLowerCase()}
2. CORAL HERON 35.5K/2011 - open Houston o/a ${one(5)}
3. M/V BLUE SPARROW, 37k / blt 2014 -- dely Mersin ${nth(7)}
4. CAPE ORCHID 37,100 / 2017 - open Durban ${nth(11)}

Pls revert with any suitable cargoes.

Best regards,
Daniel / Chartering desk
Harbourview Chartering (sample)
Mob: +00 0000 000000`,
      vessels: [
        v("AURORA KESTREL", 63, 2019, "SINGAPORE", "SG", range(2, 4)),
        v("SILVER MERIDIAN", 58, 2012, "PORT KLANG", "MY", one(3)),
        v("NORTHWIND BAY", 61, 2016, "QINGDAO", "CN", one(6)),
        v("BALTIC SWIFT", 56, 2010, "HAMBURG", "DE", range(8, 10)),
        v("TIDAL GRACE", 38, 2015, "PARANAGUA", "BR", range(8, 10)),
        v("CORAL HERON", 36, 2011, "HOUSTON", "US", one(5)),
        v("BLUE SPARROW", 37, 2014, "MERSIN", "TR", one(7)),
        v("CAPE ORCHID", 37, 2017, "DURBAN", "ZA", one(11)),
      ],
      cargoes: [],
    },
    {
      id: "sample-2", received: ago(5), from: "Redfern Shipbrokers (sample)",
      subject: "orders - pls propose",
      body: `Gd day,

pls propose suitable tonnage for below:

AA/ acct GRAINVALE
50,000 mt 10% moloo wheat
1-2 sb Rouen / Alexandria
${slash(9, 15)}
8,000 sshex eiu / 6,000 fhex
3.75% ttl

BB/
33-35,000 mts Coal
Richards Bay / Krishnapatnam
laycan ${range(12, 20).toLowerCase()}
30k shinc / 20k shinc
2.5% + 1.25%

CC/ ACC STEELHART
Supra/Ultra, geared, max 15 yrs
dely Tianjin
1 TCT via Jebel Ali w/ steels, redel Singapore-Japan
${slash(6, 10)}
abt 40-45 days
3.75% adcom

Rgds
Redfern Shipbrokers (sample)`,
      vessels: [],
      cargoes: [
        cargo({
          kind: "voyage", account: "GRAINVALE", cargo: "WHEAT", qty_min_k: 50, qty_max_k: 50, tolerance: "10% MOLOO",
          load_location: "ROUEN", load_country: "FR", discharge_location: "ALEXANDRIA", discharge_country: "EG",
          laycan: range(9, 15), rates: "8,000 SSHEX EIU / 6,000 FHEX", commission: "3.75% TTL",
        }),
        cargo({
          kind: "voyage", cargo: "COAL", qty_min_k: 33, qty_max_k: 35,
          load_location: "RICHARDS BAY", load_country: "ZA", discharge_location: "KRISHNAPATNAM", discharge_country: "IN",
          laycan: range(12, 20), rates: "30,000 SHINC / 20,000 SHINC", commission: "2.5% + 1.25%",
        }),
        cargo({
          kind: "time_charter", account: "STEELHART", cargo: "STEELS",
          load_location: "TIANJIN", load_country: "CN", discharge_location: "SINGAPORE-JAPAN",
          laycan: range(6, 10), vessel: "SUPRAMAX / ULTRAMAX, GEARED, MAX 15 YRS", duration: "40-45 DAYS",
          commission: "3.75% ADCOM", notes: "VIA JEBEL ALI",
        }),
      ],
    },
    {
      id: "sample-3", received: ago(2), from: "Harbourview Chartering (sample)",
      subject: "RE: OPEN TONNAGE // SUPRA-ULTRA + HANDIES // pls see",
      body: `Pls note update:

NORTHWIND BAY now opening Busan ${one(9).toLowerCase()}

Rest as per previous.

Daniel
Harbourview Chartering (sample)`,
      vessels: [v("NORTHWIND BAY", null, null, "BUSAN", "KR", one(9))],
      cargoes: [],
    },
  ];
}

/** The sample emails as raw text (to show what went in) and as saved emails (what the tables show). */
export function sample(): { raw: Sample[]; emails: StoredEmail[] } {
  const raw = build();
  return { raw, emails: raw.map(({ body: _, ...e }) => ({ ...e, webLink: "" })) };
}
