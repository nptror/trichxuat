CREATE TABLE IF NOT EXISTS formats (
  fingerprint TEXT PRIMARY KEY,
  name TEXT NOT NULL,
  mapping TEXT NOT NULL,
  version TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS device_sessions (
  digest TEXT PRIMARY KEY,
  kind TEXT NOT NULL,
  expires INTEGER NOT NULL
);
