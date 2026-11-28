-- One email signature (HTML) per sending address, used by the add-in on Outlook mobile.
CREATE TABLE IF NOT EXISTS signatures (
  email       TEXT PRIMARY KEY,   -- lower-cased sender address
  html        TEXT NOT NULL,
  updated_at  INTEGER NOT NULL
);
