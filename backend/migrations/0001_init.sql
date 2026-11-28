-- Outlook open/click tracking schema.
-- All timestamps are Unix epoch milliseconds (UTC).

CREATE TABLE IF NOT EXISTS messages (
  id              TEXT PRIMARY KEY,           -- client-generated, unguessable (>= 16 chars)
  subject         TEXT NOT NULL DEFAULT '',
  recipients      TEXT NOT NULL DEFAULT '[]', -- JSON array of email strings
  sender          TEXT,                       -- sender mailbox (from Office.js userProfile)
  sent_at         INTEGER NOT NULL,           -- when the message was sent (or composed, see source)
  created_at      INTEGER NOT NULL,
  source          TEXT NOT NULL DEFAULT 'onsend', -- 'onsend' | 'manual' | 'mobile-compose'
  ignored_opens   INTEGER NOT NULL DEFAULT 0  -- opens dropped because they came from the sender
);
CREATE INDEX IF NOT EXISTS idx_messages_sent_at ON messages (sent_at);
CREATE INDEX IF NOT EXISTS idx_messages_sender ON messages (sender, sent_at);

CREATE TABLE IF NOT EXISTS opens (
  id              INTEGER PRIMARY KEY AUTOINCREMENT,
  message_id      TEXT NOT NULL REFERENCES messages(id) ON DELETE CASCADE,
  opened_at       INTEGER NOT NULL,
  ip              TEXT,
  user_agent      TEXT,
  asn             INTEGER,
  as_org          TEXT,
  country         TEXT,
  classification  TEXT NOT NULL,              -- 'human' | 'automated'
  reason          TEXT                        -- why it was classified as automated
);
CREATE INDEX IF NOT EXISTS idx_opens_message ON opens (message_id, opened_at);

CREATE TABLE IF NOT EXISTS clicks (
  id              INTEGER PRIMARY KEY AUTOINCREMENT,
  message_id      TEXT NOT NULL REFERENCES messages(id) ON DELETE CASCADE,
  clicked_at      INTEGER NOT NULL,
  url             TEXT NOT NULL,
  ip              TEXT,
  user_agent      TEXT,
  asn             INTEGER,
  as_org          TEXT,
  country         TEXT,
  classification  TEXT NOT NULL,
  reason          TEXT
);
CREATE INDEX IF NOT EXISTS idx_clicks_message ON clicks (message_id, clicked_at);

-- IPs / user agents seen on authenticated API calls (i.e. the sender's own devices).
-- Opens matching these are ignored so the sender re-reading their Sent Items is not counted.
CREATE TABLE IF NOT EXISTS sender_fingerprints (
  ip          TEXT NOT NULL,
  user_agent  TEXT NOT NULL,
  last_seen   INTEGER NOT NULL,
  PRIMARY KEY (ip, user_agent)
);
CREATE INDEX IF NOT EXISTS idx_fp_ua ON sender_fingerprints (user_agent);
CREATE INDEX IF NOT EXISTS idx_fp_last_seen ON sender_fingerprints (last_seen);
