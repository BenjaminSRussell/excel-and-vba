#!/usr/bin/env python3
"""Differential parity: Rust `xlvba` vs the VBA-faithful Python reference on generated .xlsx fixtures,
plus hand-computed expectations, queue/init cases and the SQLite sidecar vs the original queue_sidecar.py.
usage: python tests/parity.py <path to xlvba> [n_random_cases]"""
import datetime as dt, json, os, random, sqlite3, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.utils.datetime import to_excel

sys.path.insert(0, str(Path(__file__).parent / "reference"))
import vba_reference as ref

BIN = str(Path(sys.argv[1]).resolve())
N = int(sys.argv[2]) if len(sys.argv) > 2 else 300
TMP = Path(tempfile.mkdtemp(prefix="xlvba_parity_"))
fails = []
passed = 0


def rust(*args):
    return subprocess.run([BIN, *map(str, args)], capture_output=True, text=True)


def norm(v):
    if isinstance(v, (dt.datetime, dt.date)):
        return round(float(to_excel(v)), 6)
    if isinstance(v, bool) or v is None or isinstance(v, str):
        return v
    return round(float(v), 9)


def snapshot(path, sheets=None):
    wb = load_workbook(path)
    out = {"order": [w.title for w in wb.worksheets]}
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                fill = c.fill.fgColor.rgb[-6:] if c.fill and c.fill.fill_type == "solid" else None
                if c.value is not None or fill:
                    cells[c.coordinate] = (norm(c.value), bool(c.font and c.font.bold) if c.row == 1 else None, fill)
        out[ws.title] = cells
    return out


def check(name, ok, detail=""):
    global passed
    if ok:
        passed += 1
    else:
        fails.append(name)
        print(f"FAIL {name} {detail}")


# ---------- fixtures ----------
D0 = dt.datetime(2025, 1, 1)


def day(n):
    return D0 + dt.timedelta(days=n)


def make(path, demand, production, extra=None, report=False, sheets=True):
    wb = Workbook()
    wb.remove(wb.active)
    if sheets:
        wd = wb.create_sheet("Demand"); wp = wb.create_sheet("Production")
        wd.append(["Demand ID", "Quantity", "Due Date", "Matched"]); wp.append(["Production ID", "Quantity", "Completion Date", "Remaining"])
        for r in demand: wd.append(r)
        for r in production: wp.append(r)
    if report:
        wr = wb.create_sheet(ref.REPORT); wr.append(["old", "stale"]); wr.append([1, 2, 3, 4, 5, 6, 7])
    for name, rows in (extra or {}).items():
        ws = wb.create_sheet(name)
        for r in rows: ws.append(r)
    if not wb.worksheets:
        wb.create_sheet("Other")
    wb.save(path)


def run_match(case, build):
    src, a, b = TMP / f"{case}.xlsx", TMP / f"{case}.ref.xlsx", TMP / f"{case}.rs.xlsx"
    build(src)
    wb = load_workbook(src)
    try:
        ref.match_production_to_demand(wb); ref_ok = True
    except ref.VbaError:
        ref_ok = False
    p = rust("match", src, "-o", b)
    check(f"{case}: both succeed or both fail", ref_ok == (p.returncode == 0), p.stderr)
    if ref_ok and p.returncode == 0:
        wb.save(a)
        sa, sb = snapshot(a), snapshot(b)
        check(f"{case}: output cells/fills identical", sa == sb,
              json.dumps({k: (sa.get(k), sb.get(k)) for k in set(sa) | set(sb) if sa.get(k) != sb.get(k)}, default=str)[:1500])


# ---------- hand-computed expectations (independent of the reference) ----------
def hand(case, demand, production, rep, dem_d, prod_d, dem_order=None):
    src, out = TMP / f"{case}.xlsx", TMP / f"{case}.rs.xlsx"
    make(src, demand, production)
    p = rust("match", src, "-o", out)
    check(f"hand {case}: runs", p.returncode == 0, p.stderr)
    wb = load_workbook(out)
    r = [[c.value for c in row] for row in wb[ref.REPORT].iter_rows(min_row=2, max_col=5)]
    check(f"hand {case}: report rows", [[norm(x) for x in row] for row in r] == rep, str(r))
    check(f"hand {case}: demand matched column", [c.value for c in wb["Demand"]["D"][1:]] == dem_d, str([c.value for c in wb["Demand"]["D"]]))
    check(f"hand {case}: production remaining", [norm(c.value) for c in wb["Production"]["D"][1:]] == prod_d)
    return wb


# A: lot spans two demands (FIFO): P1(8)->D1; P2(10)->D1(2 left)->D2(5)
wb = hand("A", [["D1", 10, day(9)], ["D2", 5, day(19)]], [["P1", 8, day(4)], ["P2", 10, day(5)]],
          [["D1", 10, 8, "P1", 8], ["D1", 10, 2, "P2", 10], ["D2", 5, 5, "P2", 10]], ["P1, P2", "P2"], [0, 3])
check("hand A: matched rows green", all(wb["Demand"].cell(r, c).fill.fgColor.rgb[-6:] == "90EE90" for r in (2, 3) for c in (1, 2, 3, 4)))
# B: lot completes after the demand is due -> no allocation
hand("B", [["D1", 10, day(9)]], [["P1", 8, day(30)]], [], [None], [8])
# C: unsorted input is sorted by date first; partially met demand is NOT marked
hand("C", [["Late", 4, day(20)], ["Early", 4, day(10)]], [["P", 6, day(1)]],
     [["Early", 4, 4, "P", 6], ["Late", 4, 2, "P", 6]], ["P", None], [0])
# D: already-matched demand (column D filled) is skipped
hand("D", [["Old", 5, day(10), "X"], ["New", 5, day(11)]], [["P", 5, day(1)]], [["New", 5, 5, "P", 5]], ["X", "P"], [0])
# E: numeric ids become text in the report/matched columns; zero-quantity demand never matches
hand("E", [[101, 3, day(10)], ["Z", 0, day(10)]], [[7, 3, day(1)]], [[101, 3, 3, "7", 3]], ["7", None], [0])

# ---------- random differential cases ----------
rnd = random.Random(20261204)
for i in range(N):
    nd, np_ = rnd.randint(1, 8), rnd.randint(1, 8)

    def date():
        k = rnd.random()
        n = rnd.randint(0, 12)
        if k < 0.1: return None
        if k < 0.2: return day(n).strftime("%Y-%m-%d")
        if k < 0.25: return day(n).strftime("%m/%d/%Y").lstrip("0").replace("/0", "/")
        return day(n)

    def qty():
        k = rnd.random()
        if k < 0.1: return 0
        if k < 0.2: return rnd.randint(1, 9) + 0.5
        if k < 0.25: return str(rnd.randint(1, 9))
        return rnd.randint(1, 12)

    def ident(prefix, j):
        return j if rnd.random() < 0.15 else f"{prefix}{rnd.randint(1, 5)}"

    demand = [[ident("D", j), qty(), date()] + (["M"] if rnd.random() < 0.15 else []) for j in range(nd)]
    prod = [[ident("P", j), qty(), date()] for j in range(np_)]
    run_match(f"rand{i}", lambda path, d=demand, p=prod: make(path, d, p, report=(i % 3 == 0)))

# error paths
run_match("err_no_sheets", lambda p: make(p, [], [], sheets=False))
run_match("err_no_rows", lambda p: make(p, [], [["P", 1, day(1)]]))
run_match("err_bad_qty", lambda p: make(p, [["D", "abc", day(1)]], [["P", 1, day(1)]]))
run_match("err_bad_date", lambda p: make(p, [["D", 1, "not a date"]], [["P", 1, day(1)]]))
run_match("extra_sheets_kept", lambda p: make(p, [["D", 2, day(3)]], [["P", 2, day(1)]], extra={"Notes": [["hello", 1.5, True]]}))

# ---------- init ----------
for case, build in (("init_new", None), ("init_existing", lambda p: make(p, [["D", 1, day(1)]], [["P", 1, day(1)]], report=True)),
                    ("init_partial", lambda p: make(p, [], [], extra={"Demand": [["mine", 1]]}, sheets=False))):
    src, a, b = TMP / f"{case}.xlsx", TMP / f"{case}.ref.xlsx", TMP / f"{case}.rs.xlsx"
    if build: build(src); wb = load_workbook(src)
    else: wb = Workbook(); wb.remove(wb.active)
    ref.initialize_environment(wb); wb.save(a)
    p = rust("init", src, "-o", b)
    check(f"{case}: runs", p.returncode == 0, p.stderr)
    check(f"{case}: identical to reference", snapshot(a) == snapshot(b), str(snapshot(a)) + "\n" + str(snapshot(b)))

# ---------- queue ----------
def qbuild(path, n):
    wb = Workbook(); ws = wb.active; ws.title = "Queue"; ws.append(["id", "payload", "status", "created_at"])
    for i in range(n): ws.append([i + 1, f"job{i}", "pending", day(i)])
    wb.save(path)

for n in (0, 1, 3):
    src, b = TMP / f"q{n}.xlsx", TMP / f"q{n}.rs.xlsx"
    qbuild(src, n)
    wb = load_workbook(src)
    now = dt.datetime(2026, 5, 6, 7, 8, 9)
    ref.enqueue(wb, "hello", now); ref.process_next(wb); ref.process_next(wb)
    wb.save(TMP / f"q{n}.ref.xlsx")
    cur = src
    for step in (("queue", "enqueue", cur, "hello", "--now", "2026-05-06 07:08:09", "-o", b), ("queue", "process-next", b), ("queue", "process-next", b)):
        p = rust(*step); check(f"queue n={n} {step[1]}", p.returncode == 0, p.stderr)
    check(f"queue n={n}: identical to reference", snapshot(TMP / f"q{n}.ref.xlsx") == snapshot(b))
p = rust("queue", "enqueue", TMP / "nosheet.xlsx", "x"); check("queue: missing workbook errors", p.returncode != 0)
make(TMP / "nq.xlsx", [["D", 1, day(1)]], [["P", 1, day(1)]]); p = rust("queue", "process-next", TMP / "nq.xlsx")
check("queue: missing Queue sheet errors", p.returncode != 0 and "Queue" in p.stderr)

# ---------- sidecar vs original python ----------
py = Path(__file__).parent / "reference" / "queue_sidecar.py"
dbs = {}
for impl in ("py", "rs"):
    db = TMP / f"{impl}.db"
    cmd = [sys.executable, str(py), "--db", str(db), "--enqueue", "demo-job", "--note", "n1"] if impl == "py" else [BIN, "sidecar", "--db", str(db), "--enqueue", "demo-job", "--note", "n1"]
    out = subprocess.run(cmd, capture_output=True, text=True)
    check(f"sidecar {impl} runs", out.returncode == 0, out.stderr)
    for _ in range(1): subprocess.run(cmd, capture_output=True)
    c = sqlite3.connect(db)
    dbs[impl] = ([r[1:] for r in c.execute("SELECT * FROM sqlite_master ORDER BY name").fetchall() if r[0] == "table"],
                 [(r[0], r[2], r[3]) for r in c.execute("SELECT id, run_id, payload, status, created_at FROM queue_items ORDER BY id")],
                 [(r[0], r[2]) for r in c.execute("SELECT id, started_at, note FROM runs ORDER BY id")],
                 out.stdout.split("'run_id'")[1] if "'run_id'" in out.stdout else out.stdout)
    c.close()
check("sidecar: same schema", dbs["py"][0] == dbs["rs"][0])
check("sidecar: same queue_items rows", dbs["py"][1] == dbs["rs"][1], str(dbs))
check("sidecar: same runs notes/ids", dbs["py"][2] == dbs["rs"][2])
check("sidecar: same stdout shape", dbs["py"][3] == dbs["rs"][3], dbs["py"][3] + dbs["rs"][3])

print(f"\nparity: {passed} passed, {len(fails)} failed")
sys.exit(1 if fails else 0)
