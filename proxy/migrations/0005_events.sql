-- Anonymous usage counts (POST /v2/event): how many times each step happened per day, and nothing else.
-- No user, IP, cookie or visitor ID is stored; `name` comes from a fixed list in worker.js (EVENTS).
CREATE TABLE events (
  day    TEXT NOT NULL,          -- YYYY-MM-DD (UTC)
  name   TEXT NOT NULL,
  count  INTEGER NOT NULL DEFAULT 0,
  PRIMARY KEY (day, name)
);
