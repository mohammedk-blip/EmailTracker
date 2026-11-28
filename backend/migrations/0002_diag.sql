-- Add-in diagnostic reports (steps reached by event handlers). Kept 7 days.
CREATE TABLE IF NOT EXISTS diag (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  created_at  INTEGER NOT NULL,
  user_agent  TEXT,
  body        TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_diag_created ON diag (created_at);
