-- Forwarding addresses (<code>@in.mailai.uk, see forward.js): one per account, reset by making a new one.
CREATE TABLE forward_addresses (
  code     TEXT PRIMARY KEY,       -- random, lowercase letters and digits: the address is the secret
  user_id  TEXT NOT NULL UNIQUE,
  created  TEXT NOT NULL
);

-- What was found in forwarded emails, waiting for the app to collect it. Never the email text: only what was
-- extracted, with the sender, subject and date. Deleted when the app collects it (POST /v2/forwarded/ack),
-- or after 14 days.
CREATE TABLE forwarded (
  id        INTEGER PRIMARY KEY AUTOINCREMENT,
  user_id   TEXT NOT NULL,
  received  TEXT NOT NULL,         -- ISO, when it reached Mail AI
  sender    TEXT,
  subject   TEXT,
  vessels   TEXT,                  -- JSON, as /v2/extract returns
  cargoes   TEXT,
  notice    TEXT                   -- instead of results: e.g. Gmail's forwarding confirmation, shown in the app
);
CREATE INDEX forwarded_user ON forwarded (user_id, id);
CREATE INDEX forwarded_received ON forwarded (received);
