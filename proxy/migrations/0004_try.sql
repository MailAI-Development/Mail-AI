-- "Try it" box on the homepage (POST /v2/try): no sign-in, so tries are counted per visitor per day.
-- key = a hash of the visitor's IP address, the day and a server secret (the IP itself is never stored),
-- or '*' for the total across everyone. Rows only exist to enforce the daily limits.
CREATE TABLE try_usage (
  key    TEXT NOT NULL,
  day    TEXT NOT NULL,          -- YYYY-MM-DD (UTC)
  count  INTEGER NOT NULL DEFAULT 0,
  PRIMARY KEY (key, day)
);
