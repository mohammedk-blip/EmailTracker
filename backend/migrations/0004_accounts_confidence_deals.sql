-- Per-user accounts, confidence labels, deal tags, individual (per-recipient) sends,
-- alerts/digests and Web Push subscriptions.

CREATE TABLE IF NOT EXISTS users (
  id              TEXT PRIMARY KEY,
  name            TEXT NOT NULL DEFAULT '',
  email           TEXT,
  role            TEXT NOT NULL DEFAULT 'member',   -- 'admin' | 'member'
  key_hash        TEXT UNIQUE,                      -- SHA-256 of the API key; NULL for 'owner' (uses the API_KEY secret)
  settings        TEXT NOT NULL DEFAULT '{}',       -- JSON, see UserSettings
  created_at      INTEGER NOT NULL,
  last_seen       INTEGER,
  last_digest_day TEXT                              -- 'YYYY-MM-DD' (user's local date) of the last digest sent
);
-- The account behind the API_KEY secret. Everything recorded so far belongs to it.
INSERT OR IGNORE INTO users (id, name, role, created_at)
VALUES ('owner', 'Owner', 'admin', CAST(strftime('%s','now') AS INTEGER) * 1000);

ALTER TABLE messages ADD COLUMN user_id TEXT NOT NULL DEFAULT 'owner';
ALTER TABLE messages ADD COLUMN tag TEXT;                          -- deal / campaign label
ALTER TABLE messages ADD COLUMN group_id TEXT;                     -- links individual copies of one send
ALTER TABLE messages ADD COLUMN state TEXT NOT NULL DEFAULT 'sent'; -- 'sent' | 'draft' (individual copy not sent yet)
ALTER TABLE messages ADD COLUMN alerted_open_at INTEGER;
ALTER TABLE messages ADD COLUMN alerted_click_at INTEGER;
CREATE INDEX IF NOT EXISTS idx_messages_user ON messages (user_id, sent_at);
CREATE INDEX IF NOT EXISTS idx_messages_tag ON messages (user_id, tag);
CREATE INDEX IF NOT EXISTS idx_messages_group ON messages (group_id);

-- confidence that a real person saw it: 'high' | 'medium' | 'low' | 'none'
-- classification becomes: 'human' (high/medium) | 'uncertain' (low) | 'automated' (none)
ALTER TABLE opens ADD COLUMN confidence TEXT NOT NULL DEFAULT 'high';
ALTER TABLE clicks ADD COLUMN confidence TEXT NOT NULL DEFAULT 'high';

UPDATE opens SET
  confidence = CASE
    WHEN classification = 'human' THEN 'high'
    WHEN reason IN ('google_image_proxy', 'yahoo_image_proxy') THEN 'medium'
    WHEN reason = 'apple_mpp' THEN 'low'
    ELSE 'none' END,
  classification = CASE
    WHEN classification = 'human' THEN 'human'
    WHEN reason IN ('google_image_proxy', 'yahoo_image_proxy') THEN 'human'
    WHEN reason = 'apple_mpp' THEN 'uncertain'
    ELSE 'automated' END;
UPDATE clicks SET confidence = CASE WHEN classification = 'human' THEN 'high' ELSE 'none' END;

-- Sender fingerprints and signatures become per-user.
CREATE TABLE sender_fingerprints_v2 (
  user_id     TEXT NOT NULL,
  ip          TEXT NOT NULL,
  user_agent  TEXT NOT NULL,
  last_seen   INTEGER NOT NULL,
  PRIMARY KEY (user_id, ip, user_agent)
);
INSERT INTO sender_fingerprints_v2 (user_id, ip, user_agent, last_seen)
  SELECT 'owner', ip, user_agent, last_seen FROM sender_fingerprints;
DROP TABLE sender_fingerprints;
ALTER TABLE sender_fingerprints_v2 RENAME TO sender_fingerprints;
CREATE INDEX IF NOT EXISTS idx_fp_user_ua ON sender_fingerprints (user_id, user_agent);
CREATE INDEX IF NOT EXISTS idx_fp_last_seen2 ON sender_fingerprints (last_seen);

CREATE TABLE signatures_v2 (
  user_id     TEXT NOT NULL,
  email       TEXT NOT NULL,
  html        TEXT NOT NULL,
  updated_at  INTEGER NOT NULL,
  PRIMARY KEY (user_id, email)
);
INSERT INTO signatures_v2 (user_id, email, html, updated_at) SELECT 'owner', email, html, updated_at FROM signatures;
DROP TABLE signatures;
ALTER TABLE signatures_v2 RENAME TO signatures;

CREATE TABLE IF NOT EXISTS push_subscriptions (
  endpoint    TEXT PRIMARY KEY,
  user_id     TEXT NOT NULL,
  p256dh      TEXT NOT NULL,
  auth        TEXT NOT NULL,
  origin      TEXT,                 -- page origin that subscribed (used for the VAPID subject and click-through)
  label       TEXT,
  created_at  INTEGER NOT NULL,
  last_ok     INTEGER,
  fail_count  INTEGER NOT NULL DEFAULT 0
);
CREATE INDEX IF NOT EXISTS idx_push_user ON push_subscriptions (user_id);

-- Small key/value store (VAPID keys for Web Push).
CREATE TABLE IF NOT EXISTS kv (k TEXT PRIMARY KEY, v TEXT NOT NULL);
