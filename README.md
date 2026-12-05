# excel-and-vba (Rust: `xlvba`)

The Excel/VBA tooling as a Rust workbook CLI (`calamine` reads, `rust_xlsxwriter` writes) plus the SQLite audit sidecar.

```bash
cargo build --release                      # target/release/xlvba
xlvba init book.xlsx                       # InitializeEnvironment: Demand / Production / Reconciliation Report sheets
xlvba match book.xlsx -o matched.xlsx      # MatchProductionToDemand: FIFO allocation + reconciliation report
xlvba queue enqueue book.xlsx "job" ; xlvba queue process-next book.xlsx   # QueueModule on the Queue sheet
xlvba sidecar --db workbooks/queue_audit.db --enqueue "demo-job"           # SQLite audit sidecar
```
Without `-o` the workbook is rewritten in place. `queue enqueue --now "2026-01-02 03:04:05"` pins the `Now` timestamp.

## Behaviour (mirrors the original macros)
- `match`: sorts Demand by due date and Production by completion date (Excel order: numbers < text < blanks, stable),
  allocates each lot FIFO across open demand due on/after the lot's completion date, writes one report row per
  allocation, fills `Demand!D` (matched lot ids, `"P1, P2"`) and green-highlights fully met rows, writes remaining
  quantity to `Production!D`, skips demand rows whose column D is already filled. Missing sheets / no data rows /
  non-numeric quantities / unparsable dates are errors (exit 1, nothing written), like the macro's MsgBox/runtime error.
- `init`: creates missing sheets with headers; the report sheet is cleared and re-headed.
- `queue`: `Enqueue` appends `id, payload, "pending", Now`; `ProcessNext` marks the first `pending` row `done`.

## Limits (see "NOT verified" in the PR)
Workbooks are read as values: formulas are flattened to values, and styles/charts/macros of untouched cells are not
carried through the rewrite (`.xlsm` is not supported; use `.xlsx`). New sheets are appended at the end (VBA inserts
before the active sheet). `Now` defaults to UTC.

## Tests
`cargo test` (unit + hand-computed cases) and `python tests/parity.py target/release/xlvba` (needs `openpyxl`): real
`.xlsx` fixtures run through the Rust CLI and `tests/reference/vba_reference.py`, a line-by-line VBA-faithful oracle
(VBA cannot run in CI), plus hand-computed expectations and the sidecar against the original `queue_sidecar.py`.
`reference/vba/*.bas` are the original VBA modules, kept untouched as the specification.
