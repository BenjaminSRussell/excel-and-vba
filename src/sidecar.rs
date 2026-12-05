//! Port of scripts/queue_sidecar.py: SQLite audit sidecar.
use anyhow::Result;
use rusqlite::{Connection, params};
use std::path::Path;

pub const SCHEMA: &str = "
CREATE TABLE IF NOT EXISTS runs (
  id INTEGER PRIMARY KEY,
  started_at TEXT NOT NULL,
  finished_at TEXT,
  note TEXT
);
CREATE TABLE IF NOT EXISTS queue_items (
  id INTEGER PRIMARY KEY,
  run_id INTEGER REFERENCES runs(id),
  payload TEXT NOT NULL,
  status TEXT NOT NULL,
  created_at TEXT NOT NULL,
  updated_at TEXT
);
CREATE TABLE IF NOT EXISTS params (
  id INTEGER PRIMARY KEY,
  run_id INTEGER REFERENCES runs(id),
  key TEXT NOT NULL,
  value TEXT NOT NULL
);
";

/// Returns (run_id). `now` is an RFC3339-ish timestamp string (Python `datetime.now(timezone.utc).isoformat()` form).
pub fn enqueue(db: &Path, payload: &str, note: &str, now: &str) -> Result<i64> {
    if let Some(parent) = db.parent().filter(|p| !p.as_os_str().is_empty()) {
        std::fs::create_dir_all(parent)?;
    }
    let conn = Connection::open(db)?;
    conn.execute_batch(SCHEMA)?;
    conn.execute(
        "INSERT INTO runs (started_at, note) VALUES (?1, ?2)",
        params![now, note],
    )?;
    let run_id = conn.last_insert_rowid();
    conn.execute(
        "INSERT INTO queue_items (run_id, payload, status, created_at) VALUES (?1, ?2, 'pending', ?3)",
        params![run_id, payload, now],
    )?;
    Ok(run_id)
}
