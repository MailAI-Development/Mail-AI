/**
 * Dev only: a made-up mailbox for trying the app without real position emails. Shown as the folder
 * "Sample emails (dev)" when running `npx vite` locally; never part of the production build.
 * About 37 vessels and 12 cargo orders across most zones, enough to film a demo. Three emails "arrive" 90 seconds, 2 minutes and 3 minutes after the page loads, to try listening.
 * Clear saved positions to run it again from scratch.
 */
import type { Folder, Message } from "./graph";

export const DEMO_FOLDER = "demo-folder";
export const demoFolder: Folder = { id: DEMO_FOLDER, name: "Sample emails (dev)", depth: 0, total: 17 };

const loaded = Date.now();
const ago = (hours: number) => new Date(loaded - hours * 3600e3).toISOString();
const after = (seconds: number) => new Date(loaded + seconds * 1000).toISOString();

const mails: (Omit<Message, "webLink"> & { at: string })[] = [
  {
    id: "demo-1", at: ago(72), received: ago(72), from: "chartering@northsea-demo.test",
    subject: "OPEN TONNAGE LIST - SUPRAMAX / ULTRAMAX",
    body: `Good morning,

Please find our open tonnage below:

MV OCEAN PEARL 58K DWT / BLT 2014 - OPEN SINGAPORE 02-05 DEC
MV ATLANTIC DAWN 63K DWT / BLT 2017 - OPEN SANTOS 10 DEC
MV KESTREL BAY 57K DWT / BLT 2011 - OPEN ISKENDERUN 05/08 DEC
MV NORDIC TERN 61K DWT / BLT 2016 - OPEN QINGDAO PPT

Pls revert with suitable cargoes.

Best regards
North Sea Chartering (demo)`,
  },
  {
    id: "demo-2", at: ago(26), received: ago(26), from: "ops@harbourline-demo.test",
    subject: "Handysize positions",
    body: `Dear all,

Our handysize positions:

1) MV OCEAN PEARL 58K/2014 OPEN PORT KLANG 06 DEC
2) MV SEA-STAR 38K/2012 OPEN GDANSK 08 DEC
3) MV CORAL SPRINT 37K/2013 OPEN PORT ELLWOOD 12 DEC
4) MV GREY HERON 35K/2009 OPEN PORT ELLWOOD 14 DEC
5) MV LUNA GRACE 34K/2010 OPEN 20 DEC, DELY PORT TBA

Thanks and regards
Harbourline Ops (demo)`,
  },
  {
    id: "demo-3", at: ago(5), received: ago(5), from: "sam@example-demo.test",
    subject: "Lunch on Friday?",
    body: "Hi, are you free for lunch on Friday? There's a new place near the office. Sam",
  },
  {
    id: "demo-4", at: ago(2), received: ago(2), from: "chartering@northsea-demo.test",
    subject: "RE: OPEN TONNAGE LIST - updated",
    body: `Updated positions:

MV SEASTAR 38K/2012 OPEN ROSTOCK 15 DEC
KESTREL BAY OPEN MERSIN 09 DEC

Rest as per previous list.

North Sea Chartering (demo)`,
  },
  {
    id: "demo-10", at: ago(50), received: ago(50), from: "desk@meridian-demo.test",
    subject: "MERIDIAN OPEN TONNAGE - PMAX / KMAX",
    body: `Morning all,

Pls see our Panamax / Kamsarmax positions:

MV SILVER ALBATROSS 82K / 2018 OPEN QINGDAO 08-10 DEC
MV CAPE LANTERN 81K / 2015 OPEN KRISHNAPATNAM 11 DEC
MV ORION FIELD 76K / 2010 OPEN GIBRALTAR 09 DEC
MV TAMARIND STAR 82K / 2020 OPEN RICHARDS BAY 14-16 DEC
MV HALCYON BAY 79K / 2013 OPEN PORT HEDLAND 12 DEC
MV NORTHERN LYRE 82K / 2017 OPEN SANTOS 18 DEC
MV VESTA CROWN 75K / 2008 OPEN AMSTERDAM 10 DEC

Pls send firm cargo ideas.

Rgds
Meridian Desk (demo)`,
  },
  {
    id: "demo-11", at: ago(40), received: ago(40), from: "chartering@coastwise-demo.test",
    subject: "SUPRAS / ULTRAS OPEN - MED / CONT / BSEA",
    body: `Gm,

MV ADRIA SKY 63K/2019 OPEN CANAKKALE 07 DEC
MV LIGURIAN WAVE 58K/2012 OPEN GENOA 09-12 DEC
MV MARBLE COVE 61K/2016 OPEN ISKENDERUN 11 DEC
MV SAFFRON TIDE 56K/2011 OPEN ALEXANDRIA 10 DEC
MV BRIGHT KESTREL 64K/2021 OPEN ANTWERP 13 DEC
MV OAKHAVEN 57K/2010 OPEN CONSTANTZA 08 DEC
MV PELAGIA 60K/2015 OPEN TARRAGONA 15 DEC

All geared 4x30t cranes, grabs fitted except OAKHAVEN.

Coastwise Chartering (demo)`,
  },
  {
    id: "demo-12", at: ago(20), received: ago(20), from: "ops@eastgate-demo.test",
    subject: "EASTGATE SHIPPING - FAR EAST / SE ASIA POSITIONS",
    body: `Dear Sirs,

Kindly find our positions for your cargo:

M/V JADE HORIZON - 63,500 DWT - BLT 2018 - OPEN KOHSICHANG 06/08 DEC
M/V LOTUS PIONEER - 57,000 DWT - BLT 2012 - OPEN HAIPHONG 09 DEC
M/V GOLDEN FINCH - 38,200 DWT - BLT 2014 - OPEN MANILA 10 DEC
M/V AMBER SOUND - 61,000 DWT - BLT 2017 - OPEN SAMARINDA 11/13 DEC
M/V KAIMANA - 35,800 DWT - BLT 2011 - OPEN INCHEON 12 DEC
M/V RIVER SENTINEL - 58,000 DWT - BLT 2013 - OPEN CHITTAGONG 14 DEC

Best regards,
Eastgate Ops (demo)`,
  },
  {
    id: "demo-13", at: ago(12), received: ago(12), from: "desk@atlantic-demo.test",
    subject: "Atlantic handies open - ECSA / USG / WAFR",
    body: `Hi team,

Handies prompt:

- MV SOUTHERN CROSSING 39K/2016 open Paranagua 10 Dec
- MV COPPER BELL 37K/2012 open Rio Grande 12 Dec
- MV TIDEWATER 38K/2015 open Houston 09 Dec
- MV CEDAR GROVE 34K/2009 open New Orleans 11 Dec
- MV ATLAS DUNE 36K/2013 open Abidjan 13 Dec
- MV RED PELICAN 33K/2008 open Lagos 15 Dec

Atlantic Desk (demo)`,
  },
  {
    id: "demo-14", at: ago(9), received: ago(9), from: "chartering@coastwise-demo.test",
    subject: "RE: SUPRAS / ULTRAS OPEN - updated",
    body: `Update:

MV MARBLE COVE now open MERSIN 12 DEC
MV LIGURIAN WAVE fixed, pls delete

Rest unchanged.

Coastwise Chartering (demo)`,
  },
  {
    id: "demo-15", at: ago(36), received: ago(36), from: "chartering@baltic-demo.test",
    subject: "Cargo orders - various",
    body: `Pls offer:

1) 55,000 MT 10PCT COAL
RICHARDS BAY / KRISHNAPATNAM
15-24 DEC
30,000 SHINC / 25,000 SHINC
3.75 PCT TTL

2) 33,000 MT 10PCT SOYABEAN MEAL
PARANAGUA / RAVENNA
20-30 DEC
6,000 SSHEX / 4,000 SSHEX
5 PCT TTL

3) ACCT STEELWAY
35,000 MT 5PCT STEEL COILS
TIANJIN / JEBEL ALI
10-15 DEC
3.75 PCT

Baltic Desk (demo)`,
  },
  {
    id: "demo-16", at: ago(16), received: ago(16), from: "desk@meridian-demo.test",
    subject: "FIRM ORDERS - PLS PROPOSE",
    body: `Gd day

1/ 70,000 MT 10PCT IRON ORE - PORT HEDLAND / QINGDAO - 12-20 DEC - 50,000 SHINC / 30,000 SHINC - 3.75 PCT

2/ ACC GRAINLINK - KMX/PMX - DELY GIBRALTAR - 1 TCT VIA ECSA - REDEL SKAW-PASSERO - 14-18 DEC - ABT 55-60 DAYS - 5 PCT TTL

3/ 25,000 MT 10PCT UREA - YUZHNY / MERSIN - 08-15 DEC - 5,000 SSHEX / 3,000 SSHEX - 2.5 PCT

Meridian Desk (demo)`,
  },
  {
    id: "demo-17", at: ago(4), received: ago(4), from: "ops@eastgate-demo.test",
    subject: "Fresh orders: clinker / nickel ore / TC",
    body: `Dear all,

(a) 50,000 MT 10PCT CLINKER, SAMARINDA / CHITTAGONG, 10-16 DEC, 8,000 / 5,000 SHINC, 3.75 PCT
(b) 54,000 MT 10PCT NICKEL ORE, KOLONODALE / LIANYUNGANG, 12-18 DEC, 10,000 / 15,000 SHINC, 3.75 PCT
(c) ACC SUNRIDGE, SUPRA/ULTRA, DELY KOHSICHANG, 1 TCT VIA AUSTRALIA, REDEL SINGAPORE-JAPAN RANGE, 08-12 DEC, DUR 35-40 DAYS, 3.75 PCT

Eastgate Ops (demo)`,
  },
  {
    id: "demo-7", at: ago(30), received: ago(30), from: "chartering@baltic-demo.test",
    subject: "45,000 MT 10PCT WHEAT - ROUEN / ALGIERS",
    body: `Gd day

Pls offer firm for acct GRAINCO:

45,000 MT 10 PCT MOLOO BULK WHEAT SF ABT 46'
1SB ROUEN / 1SB ALGIERS
LAYCAN 10/18 DEC
8,000 SSHEX EIU / 5,000 FHEX EIU
3.75 PCT TTL

Pls revert
Baltic Desk (demo)`,
  },
  {
    id: "demo-8", at: ago(6), received: ago(6), from: "ops@harbourline-demo.test",
    subject: "Orders - pls propose",
    body: `Pls propose suitable tonnage:

1) ACC ORELINE
SUPRAMAX / ULTRAMAX, GEARED, MAX 15 YRS
DELY SINGAPORE
1 TCT VIA INDONESIA WITH COAL
REDEL WCI
LAYCAN 12/16 DEC
DUR ABT 25-30 DAYS
3.75 PCT ADCOM

2) Rouen / Algiers 45,000 mt 10pct wheat
10-18 Dec, 8,000 sshex / 5,000 fhex
3.75 pct

Harbourline Ops (demo)`,
  },
  {
    id: "demo-9", at: after(120), received: after(120), from: "chartering@baltic-demo.test",
    subject: "FRESH CARGO - 30K SUGAR SANTOS / CHITTAGONG",
    body: `Fully firm:

30,000 MT 10PCT BAGGED SUGAR
SANTOS / CHITTAGONG
END DEC
2,500 / 1,500 SSHEX
2.5 PCT TTL

Baltic Desk (demo)`,
  },
  {
    id: "demo-5", at: after(90), received: after(90), from: "ops@harbourline-demo.test",
    subject: "Fresh positions - pls note",
    body: `Fresh tonnage:

MV NORDIC TERN 61K/2016 OPEN BUSAN 11 DEC
MV IRON WILLOW 82K/2019 OPEN PARADIP 13 DEC

Harbourline Ops (demo)`,
  },
  {
    id: "demo-6", at: after(180), received: after(180), from: "chartering@northsea-demo.test",
    subject: "OCEAN PEARL - open",
    body: "MV OCEAN PEARL 58K/2014 NOW OPEN SINGAPORE 14 DEC\n\nNorth Sea Chartering (demo)",
  },
];

/** Same shape as graph.listMessages: newest first, only emails that have "arrived" by now. */
export async function* demoMessages(since: Date, until: Date): AsyncGenerator<Message[]> {
  const now = Date.now();
  yield mails
    .filter((m) => new Date(m.at).getTime() <= now && m.received >= since.toISOString() && m.received < until.toISOString())
    .sort((a, b) => b.received.localeCompare(a.received))
    .map(({ at: _, ...m }) => ({ ...m, webLink: "#" }));
}
