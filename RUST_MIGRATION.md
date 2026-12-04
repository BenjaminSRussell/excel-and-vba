# Rust migration plan

## Current stack

| Path | Language | Lines | Role |
| --- | --- | --- | --- |
| `src/modules/MatchProductionToDemand.bas` | VBA | 121 | FIFO allocation of production lots to demand rows, plus a reconciliation report |
| `src/modules/InitializeEnvironment.bas` | VBA | 82 | Creates the Demand, Production and report sheets |
| `src/modules/QueueModule.bas` | VBA | 26 | FIFO queue helpers (`Enqueue`, `ProcessNext`) on a `Queue` sheet |
| `scripts/queue_sidecar.py` | Python | 55 | Writes `runs` and `queue_items` audit rows to a SQLite sidecar |
| `docs/`, `README.md`, `workbooks/README.md` | Markdown | - | Layout, schema and manual test notes |

The VBA runs inside `.xlsm` workbooks that are never committed (see `.gitignore`).

## What converts to Rust, and why

**Phase 1 (this branch): FIFO matcher.** `MatchProductionToDemand.bas` is pure
allocation logic: sort two lists by date, spread each lot across eligible demand, and
record the result. It is the most valuable part of the repo and the easiest to test,
and in VBA its only check is manual. The Rust port lives in `rust/src/fifo.rs` as
`match_production_to_demand`. It takes plain slices and returns the report rows and
the updated demand and production state, so no Excel object model is involved.

Behaviour kept from the VBA:
- Demand is served in due-date order and production in completion-date order.
- A lot only fills demand due on or after its completion date.
- A demand row counts as matched only when fully met; partial fills still appear in the report.
- Demand already matched by an earlier run is skipped.

**Later phases (not started):**
- Phase 2: `QueueModule` (FIFO queue state machine) and the SQLite audit schema,
  in one Rust CLI (`queue-sidecar`) that replaces `scripts/queue_sidecar.py`.
  The Python script uses only `sqlite3` and `argparse`, so the port is direct.
- Phase 3: Excel I/O. Read and write `.xlsx` and `.xlsm` with `calamine` and
  `rust_xlsxwriter`, so the matcher can run from a command line on the same workbook
  without VBA. Check the `.xlsm` macro-preservation limits before committing to this.

## What stays, and why

- **VBA UI and sheet handling (`InitializeEnvironment.bas`, the `MsgBox` flows).**
  These only exist to drive the Excel object model and show dialogs. Rust gains
  nothing here, and a Rust rewrite would not run inside the workbook.
- **The workbook itself (`.xlsm`).** It holds the user's data and layout, so it stays
  the front end. Rust does the computation behind it.
- **`docs/` and the schema notes.** These remain the reference for both sides.

## Crate choices

| Crate | Use | Why |
| --- | --- | --- |
| `chrono` | `NaiveDate` for due and completion dates | Standard date type with ordering and no time zones |
| `thiserror` | `MatchError` | Typed errors that map to the VBA's "no rows" messages |

Phase 2 is planned around `rusqlite` (SQLite), `clap` (CLI) and `anyhow`. Phase 3 is
planned around `calamine` and `rust_xlsxwriter`.

## Build and test

```bash
cd rust
cargo build
cargo test        # 12 unit tests in src/fifo.rs
cargo clippy --all-targets
```

The crate depends on nothing outside `chrono` and `thiserror`. `target/` is gitignored.

## Risks

- **Floating point.** Quantities are `f64`. The VBA compares with `<= 0` directly, and
  so does the port. Fractional quantities could leave rounding residue, so Phase 2
  should decide whether to use a fixed-point or decimal type.
- **Sort stability.** VBA `Range.Sort` is not guaranteed stable. The port uses a stable
  sort, so ties keep input order. The two can disagree on tied dates. This is a deliberate
  difference, documented in `rust/src/fifo.rs`.
- **Date types.** VBA dates are Excel serials and Rust uses `NaiveDate`. Phase 3 must
  convert at the boundary and handle blank or text dates explicitly.
- **Parity.** The Rust crate has no comparison against a real workbook yet. Before
  relying on it, run the same demand and production data through the VBA and the crate
  and diff the reports.
- **Scope.** The VBA lives in an `.xlsm` file that is not in this repo, so the
  migration cannot be verified end to end here.
