//! xlvba: workbook CLI reproducing the excel-and-vba macros.
mod book;
mod macros;
mod sidecar;
mod vba;
mod xlsx;

use anyhow::{Context, Result};
use book::Book;
use clap::{Parser, Subcommand};
use std::path::PathBuf;

#[derive(Parser)]
#[command(
    name = "xlvba",
    version,
    about = "Excel/VBA calculation and queue tooling (Rust)"
)]
struct Cli {
    #[command(subcommand)]
    cmd: Cmd,
}

#[derive(Subcommand)]
enum Cmd {
    /// InitializeEnvironment: create Demand, Production and Reconciliation Report sheets (creates the workbook if missing)
    Init {
        workbook: PathBuf,
        #[arg(short, long)]
        out: Option<PathBuf>,
    },
    /// MatchProductionToDemand: FIFO-allocate production lots to demand rows and write the reconciliation report
    Match {
        workbook: PathBuf,
        #[arg(short, long)]
        out: Option<PathBuf>,
    },
    /// QueueModule: Enqueue / ProcessNext on the Queue sheet
    Queue {
        #[command(subcommand)]
        op: QueueOp,
    },
    /// SQLite audit sidecar (formerly scripts/queue_sidecar.py)
    Sidecar {
        #[arg(long, default_value = "workbooks/queue_audit.db")]
        db: PathBuf,
        #[arg(long)]
        enqueue: String,
        #[arg(long, default_value = "python-helper")]
        note: String,
    },
}

#[derive(Subcommand)]
enum QueueOp {
    Enqueue {
        workbook: PathBuf,
        payload: String,
        /// timestamp for `Now` as YYYY-MM-DD[ HH:MM:SS] (default: current UTC time)
        #[arg(long)]
        now: Option<String>,
        #[arg(short, long)]
        out: Option<PathBuf>,
    },
    ProcessNext {
        workbook: PathBuf,
        #[arg(short, long)]
        out: Option<PathBuf>,
    },
}

fn load(path: &std::path::Path, may_create: bool) -> Result<(Book, Option<PathBuf>)> {
    if path.exists() {
        let mut b = Book::read(path)?;
        b.load_formulas(path)?;
        Ok((b, Some(path.to_path_buf())))
    } else if may_create {
        Ok((Book::blank(), None))
    } else {
        anyhow::bail!("cannot open {}: file not found", path.display())
    }
}

fn now_serial() -> f64 {
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs_f64())
        .unwrap_or(0.0);
    secs / 86400.0 + 25569.0
}

fn main() {
    if let Err(e) = run() {
        eprintln!("Error: {e:#}");
        std::process::exit(1);
    }
}

fn run() -> Result<()> {
    run_with(Cli::parse())
}

fn run_with(cli: Cli) -> Result<()> {
    match cli.cmd {
        Cmd::Init { workbook, out } => {
            let (mut b, src) = load(&workbook, true)?;
            let orig = b.clone();
            println!("{}", macros::initialize_environment(&mut b));
            b.write_back(src.as_deref(), &orig, out.as_ref().unwrap_or(&workbook))
        }
        Cmd::Match { workbook, out } => {
            let (mut b, src) = load(&workbook, false)?;
            let orig = b.clone();
            println!("{}", macros::match_production_to_demand(&mut b)?);
            b.write_back(src.as_deref(), &orig, out.as_ref().unwrap_or(&workbook))
        }
        Cmd::Queue { op } => match op {
            QueueOp::Enqueue {
                workbook,
                payload,
                now,
                out,
            } => {
                let (mut b, src) = load(&workbook, false)?;
                let orig = b.clone();
                let serial = match now {
                    Some(s) => vba::to_date(&book::Cell::Str(s)).context("--now")?,
                    None => now_serial(),
                };
                macros::enqueue(&mut b, &payload, serial)?;
                b.write_back(src.as_deref(), &orig, out.as_ref().unwrap_or(&workbook))
            }
            QueueOp::ProcessNext { workbook, out } => {
                let (mut b, src) = load(&workbook, false)?;
                let orig = b.clone();
                if !macros::process_next(&mut b)? {
                    println!("No pending rows.");
                }
                b.write_back(src.as_deref(), &orig, out.as_ref().unwrap_or(&workbook))
            }
        },
        Cmd::Sidecar { db, enqueue, note } => {
            let now = sidecar_now();
            let run_id = sidecar::enqueue(&db, &enqueue, &note, &now)?;
            println!(
                "{{'db': '{}', 'run_id': {}, 'payload': '{}'}}",
                db.display(),
                run_id,
                enqueue
            );
            Ok(())
        }
    }
}

/// `datetime.now(timezone.utc).isoformat()` -> 2026-12-05T01:02:03.123456+00:00
fn sidecar_now() -> String {
    let d = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .unwrap_or_default();
    let (days, rem) = ((d.as_secs() / 86400) as i64, d.as_secs() % 86400);
    // civil-from-days
    let z = days + 719468;
    let era = z.div_euclid(146097);
    let doe = z - era * 146097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let day = doy - (153 * mp + 2) / 5 + 1;
    let month = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = yoe + era * 400 + i64::from(month <= 2);
    format!(
        "{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}.{:06}+00:00",
        rem / 3600,
        rem % 3600 / 60,
        rem % 60,
        d.subsec_micros()
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use book::Cell;

    /// Review M1: a non-finite quantity must fail like VBA and leave the workbook byte-for-byte untouched.
    #[test]
    fn nonfinite_quantity_errors_and_leaves_workbook_untouched() {
        let dir = std::env::temp_dir().join(format!("xlvba-nonfinite-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        for bad in ["inf", "NaN", "1e400", "-Infinity"] {
            let wb = dir.join(format!("wb-{}.xlsx", bad.replace('-', "m")));
            let mut b = Book::blank();
            let orig = b.clone();
            macros::initialize_environment(&mut b);
            let (d, p) = (b.find("Demand").unwrap(), b.find("Production").unwrap());
            b.sheets[d].set(2, 1, Cell::Str("D1".into()));
            b.sheets[d].set(2, 2, Cell::Num(5.0));
            b.sheets[d].set(2, 3, Cell::Date(45000.0));
            b.sheets[p].set(2, 1, Cell::Str("P1".into()));
            b.sheets[p].set(2, 2, Cell::Str(bad.into()));
            b.sheets[p].set(2, 3, Cell::Date(44990.0));
            b.write_back(None, &orig, &wb).unwrap();
            let before = std::fs::read(&wb).unwrap();
            let cli = Cli::parse_from(["xlvba", "match", wb.to_str().unwrap()]);
            let err = run_with(cli).expect_err(bad).to_string();
            assert!(
                err.contains("Type mismatch") || err.contains("Overflow"),
                "{bad}: {err}"
            );
            assert_eq!(
                std::fs::read(&wb).unwrap(),
                before,
                "{bad}: workbook changed"
            );
            assert!(!wb.with_extension("xlsx.tmp").exists());
        }
        std::fs::remove_dir_all(&dir).ok();
    }
}
