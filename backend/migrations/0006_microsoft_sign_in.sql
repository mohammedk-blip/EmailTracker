-- Sign in with Microsoft.
-- An identity is one Microsoft account (tenant id + object id). Several identities can belong
-- to one tracker user (the same person with mailboxes in two organisations).
CREATE TABLE IF NOT EXISTS identities (
  id         TEXT PRIMARY KEY,          -- 'ms:<tenant id>:<object id>'
  user_id    TEXT NOT NULL,
  email      TEXT NOT NULL,             -- sign-in name at the time of linking (lower case)
  created_at INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_identities_user ON identities (user_id);

-- A session is what a signed-in Outlook mailbox or browser holds instead of an API key.
-- Only the SHA-256 of the token is stored.
CREATE TABLE IF NOT EXISTS sessions (
  token_hash TEXT PRIMARY KEY,
  user_id    TEXT NOT NULL,
  label      TEXT NOT NULL DEFAULT '',  -- e.g. 'Outlook · name@firm.com' or 'Dashboard'
  created_at INTEGER NOT NULL,
  last_seen  INTEGER NOT NULL,
  expires_at INTEGER NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_sessions_user ON sessions (user_id);
