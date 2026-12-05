# excel-and-vba (Rust: `xlvba`)

The Excel/VBA tooling as a Rust workbook CLI (`calamine` reads values; the workbook is edited in place at the OOXML level) plus the SQLite audit sidecar.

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
The .xlsx package is edited in place: every zip part the macros do not change (other sheets, styles, defined names,
charts, ...) is copied byte-for-byte; touched sheets keep their formulas, styles, column widths, merges etc. (sorted rows
move together with their formats). Limits: no `.xlsm`; a formula inside the sorted range (A2:D) is refused rather
than rewritten; new sheets are appended at the end (VBA inserts before the active sheet); `Now` defaults to UTC;
strings written by the macros are inline strings; no autofit. Like Excel, numeric-looking text written via
`.Value =` becomes a number (dates/percent/currency strings are not modelled).

## Tests
`cargo test` (unit + hand-computed cases) and `python tests/parity.py target/release/xlvba` (needs `openpyxl`): real
`.xlsx` fixtures run through the Rust CLI and `tests/reference/vba_reference.py`, a line-by-line VBA-faithful oracle
(VBA cannot run in CI), plus hand-computed expectations and the sidecar against the original `queue_sidecar.py`.
`reference/vba/*.bas` are the original VBA modules, kept untouched as the specification.

Round trip: `tests/parity.py` builds a richly formatted workbook (formulas, number formats, an untouched extra sheet,
defined names) and asserts untouched zip parts are byte-identical and untouched cells keep value and style.
Real Excel: `tests/excel_com.ps1` (Windows + Excel) runs the Excel-dependent parts of `MatchProductionToDemand`
(Range.Sort, End(xlUp), Value coercion) through COM on the fixtures; `tests/excel_compare.py` diffs against xlvba (60/60 identical).
