//! Ports of the VBA modules: InitializeEnvironment, MatchProductionToDemand, QueueModule.
use crate::book::{Book, Cell, Sheet};
use crate::vba::*;
use anyhow::{Result, bail};

pub const REPORT: &str = "Reconciliation Report";
const GREEN: u32 = 0x90_EE_90; // RGB(144, 238, 144)

fn header(ws: &mut Sheet, titles: &[&str]) {
    for (i, t) in titles.iter().enumerate() {
        ws.set(1, i + 1, Cell::Str((*t).into()));
    }
    ws.style_mut(1, 1); // ensure row 1 styles exist
    for i in 1..=titles.len() {
        ws.style_mut(1, i).bold = true;
    }
    ws.autofit = true;
}

/// `GetOrCreateSheet`: new sheets get type-specific headers; existing ones are untouched.
fn get_or_create(book: &mut Book, name: &str) -> usize {
    if let Some(i) = book.find(name) {
        return i;
    }
    let i = book.add(name);
    book.touched.insert(name.to_string());
    match name {
        "Demand" => header(&mut book.sheets[i], &["Demand ID", "Quantity", "Due Date"]),
        "Production" => header(
            &mut book.sheets[i],
            &["Production ID", "Quantity", "Completion Date"],
        ),
        _ => {}
    }
    i
}

/// `PrepareReconciliationWorksheet`: reuse (clearing everything) or create, then write headers.
fn prepare_report(book: &mut Book) -> usize {
    let i = match book.find(REPORT) {
        Some(i) => {
            let name = book.sheets[i].name.clone();
            book.sheets[i] = Sheet::new(&name);
            book.reset.insert(name);
            i
        }
        None => book.add(REPORT),
    };
    let n = book.sheets[i].name.clone();
    book.touched.insert(n);
    header(
        &mut book.sheets[i],
        &[
            "Demand ID",
            "Demand Quantity",
            "Fulfillment Quantity",
            "Production ID",
            "Production Quantity",
        ],
    );
    i
}

pub fn initialize_environment(book: &mut Book) -> String {
    get_or_create(book, "Demand");
    get_or_create(book, "Production");
    prepare_report(book);
    "Environment successfully initialized. Sheets and global variables are ready.".into()
}

fn sort_block(ws: &mut Sheet, last_row: usize) -> Vec<usize> {
    // rngDemand.Sort Key1:=Columns("C"), Ascending, Header:=xlNo over A2:D<last>: rows move as units (A:D), stable
    let block: Vec<Vec<Cell>> = (2..=last_row)
        .map(|r| (1..=4).map(|c| ws.get(r, c).clone()).collect())
        .collect();
    let mut idx: Vec<usize> = (0..block.len()).collect();
    idx.sort_by(|&a, &b| cmp_cells(&block[a][2], &block[b][2])); // stable
    for (i, &src) in idx.iter().enumerate() {
        for (c, v) in block[src].iter().enumerate() {
            ws.set(i + 2, c + 1, v.clone());
        }
    }
    idx
}

/// Returns the MsgBox text on success; Err carries the message of a VBA MsgBox(vbExclamation)/runtime error.
pub fn match_production_to_demand(book: &mut Book) -> Result<String> {
    let (Some(di), Some(pi)) = (book.find("Demand"), book.find("Production")) else {
        bail!("The Demand and Production sheets are required. Run InitializeEnvironment first.");
    };
    let last_d = book.sheets[di].last_row(1);
    let last_p = book.sheets[pi].last_row(1);
    if last_d < 2 || last_p < 2 {
        bail!("No demand or production rows to match (data starts on row 2).");
    }
    let ri = prepare_report(book);
    let mut next = 2usize;

    for (name, sheet, last) in [("Demand", di, last_d), ("Production", pi, last_p)] {
        let _ = name;
        for r in 2..=last {
            for c in 1..=4 {
                let key = (book.sheets[sheet].name.to_lowercase(), r, c);
                if book.formulas.contains(&key) {
                    bail!(
                        "{}!{}{} contains a formula inside the sorted range A2:D{}; refusing to rewrite it",
                        book.sheets[sheet].name,
                        (b'A' + (c - 1) as u8) as char,
                        r,
                        last
                    );
                }
            }
        }
    }
    let (dn, pn) = (book.sheets[di].name.clone(), book.sheets[pi].name.clone());
    let perm_d = sort_block(&mut book.sheets[di], last_d);
    let perm_p = sort_block(&mut book.sheets[pi], last_p);
    book.perms.insert(dn.clone(), (2, perm_d));
    book.perms.insert(pn.clone(), (2, perm_p));
    book.touched.insert(dn);
    book.touched.insert(pn);

    let mut remaining = vec![0.0f64; last_d + 1];
    let mut lots = vec![String::new(); last_d + 1];
    #[allow(clippy::needless_range_loop)]
    for d in 2..=last_d {
        let ws = &book.sheets[di];
        remaining[d] = if is_blank_str(ws.get(d, 4)) {
            to_double(ws.get(d, 2))?
        } else {
            0.0
        };
    }

    for p in 2..=last_p {
        let (prod_id, prod_qty, prod_date) = {
            let ws = &book.sheets[pi];
            (
                to_string(ws.get(p, 1)),
                to_double(ws.get(p, 2))?,
                to_date(ws.get(p, 3))?,
            )
        };
        let mut prod_remaining = prod_qty;
        for d in 2..=last_d {
            if prod_remaining <= 0.0 {
                break;
            }
            let demand_date = to_date(book.sheets[di].get(d, 3))?;
            if remaining[d] > 0.0 && prod_date <= demand_date {
                let fulfil = prod_remaining.min(remaining[d]);
                remaining[d] -= fulfil;
                prod_remaining -= fulfil;
                if lots[d].is_empty() {
                    lots[d] = prod_id.clone();
                } else {
                    lots[d] = format!("{}, {}", lots[d], prod_id);
                }
                let (a, b) = (
                    book.sheets[di].get(d, 1).clone(),
                    book.sheets[di].get(d, 2).clone(),
                );
                let rep = &mut book.sheets[ri];
                let coerce = |c: Cell| match c {
                    Cell::Str(s) => crate::vba::assign_str(&s),
                    o => o,
                };
                rep.set(next, 1, coerce(a));
                rep.set(next, 2, coerce(b));
                rep.set(next, 3, Cell::Num(fulfil));
                rep.set(next, 4, crate::vba::assign_str(&prod_id));
                rep.set(next, 5, Cell::Num(prod_qty));
                next += 1;
                if remaining[d] <= 0.0 {
                    let ws = &mut book.sheets[di];
                    ws.set(d, 4, crate::vba::assign_str(&lots[d]));
                    for c in 1..=4 {
                        ws.style_mut(d, c).fill = Some(GREEN);
                    }
                }
            }
        }
        book.sheets[pi].set(p, 4, Cell::Num(prod_remaining));
    }
    Ok("Production-to-demand matching completed and reconciliation report generated.".into())
}

/// `QueueModule.Enqueue`; `now` is the Excel serial for `Now`.
pub fn enqueue(book: &mut Book, payload: &str, now: f64) -> Result<()> {
    let Some(i) = book.find("Queue") else {
        bail!("Subscript out of range: worksheet \"Queue\" does not exist");
    };
    let qn = book.sheets[i].name.clone();
    book.touched.insert(qn);
    let ws = &mut book.sheets[i];
    let next = ws.last_row(1) + 1;
    ws.set(next, 1, Cell::Num((next - 1) as f64));
    ws.set(next, 2, crate::vba::assign_str(payload));
    ws.set(next, 3, Cell::Str("pending".into()));
    ws.set(next, 4, Cell::Date(now));
    Ok(())
}

/// `QueueModule.ProcessNext`: marks the first pending row done; returns whether one was found.
pub fn process_next(book: &mut Book) -> Result<bool> {
    let Some(i) = book.find("Queue") else {
        bail!("Subscript out of range: worksheet \"Queue\" does not exist");
    };
    let qn = book.sheets[i].name.clone();
    book.touched.insert(qn);
    let ws = &mut book.sheets[i];
    for r in 2..=ws.last_row(1) {
        if matches!(ws.get(r, 3), Cell::Str(s) if s == "pending") {
            ws.set(r, 3, Cell::Str("done".into()));
            return Ok(true);
        }
    }
    Ok(false)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(v: &str) -> Cell {
        Cell::Str(v.into())
    }

    fn book(demand: &[(&str, f64, f64)], prod: &[(&str, f64, f64)]) -> Book {
        let mut b = Book::default();
        let (d, p) = (b.add("Demand"), b.add("Production"));
        for (i, (id, q, due)) in demand.iter().enumerate() {
            b.sheets[d].set(i + 2, 1, s(id));
            b.sheets[d].set(i + 2, 2, Cell::Num(*q));
            b.sheets[d].set(i + 2, 3, Cell::Date(*due));
        }
        for (i, (id, q, done)) in prod.iter().enumerate() {
            b.sheets[p].set(i + 2, 1, s(id));
            b.sheets[p].set(i + 2, 2, Cell::Num(*q));
            b.sheets[p].set(i + 2, 3, Cell::Date(*done));
        }
        b
    }

    #[test]
    fn lot_spans_two_demands_fifo() {
        // hand computed: P1(8)->D1 ; P2(10)->D1(2) then D2(5), 3 left
        let mut b = book(
            &[("D1", 10.0, 45000.0), ("D2", 5.0, 45010.0)],
            &[("P1", 8.0, 44990.0), ("P2", 10.0, 44991.0)],
        );
        match_production_to_demand(&mut b).unwrap();
        let r = &b.sheets[b.find(REPORT).unwrap()];
        let row = |n| {
            (
                r.get(n, 1).clone(),
                r.get(n, 3).clone(),
                r.get(n, 4).clone(),
            )
        };
        assert_eq!(row(2), (s("D1"), Cell::Num(8.0), s("P1")));
        assert_eq!(row(3), (s("D1"), Cell::Num(2.0), s("P2")));
        assert_eq!(row(4), (s("D2"), Cell::Num(5.0), s("P2")));
        let d = &b.sheets[b.find("Demand").unwrap()];
        assert_eq!(d.get(2, 4), &s("P1, P2"));
        assert_eq!(d.get(3, 4), &s("P2"));
        let p = &b.sheets[b.find("Production").unwrap()];
        assert_eq!(
            (p.get(2, 4), p.get(3, 4)),
            (&Cell::Num(0.0), &Cell::Num(3.0))
        );
    }

    #[test]
    fn errors_leave_book_unchanged() {
        let mut b = Book::default();
        assert!(match_production_to_demand(&mut b).is_err());
        let mut b = book(&[], &[("P", 1.0, 1.0)]);
        assert!(match_production_to_demand(&mut b).is_err());
        assert!(b.find(REPORT).is_none());
    }

    #[test]
    fn queue_doc_scenario_three_enqueue_two_process() {
        // docs/queue_workbook.md manual test: enqueue three, ProcessNext twice => two done, one pending
        let mut b = Book::default();
        let q = b.add("Queue");
        for (i, t) in ["id", "payload", "status", "created_at"].iter().enumerate() {
            b.sheets[q].set(1, i + 1, s(t));
        }
        for n in ["a", "b", "c"] {
            enqueue(&mut b, n, 46000.5).unwrap();
        }
        assert!(process_next(&mut b).unwrap() && process_next(&mut b).unwrap());
        let ws = &b.sheets[q];
        let st: Vec<_> = (2..=4).map(|r| ws.get(r, 3).clone()).collect();
        assert_eq!(st, vec![s("done"), s("done"), s("pending")]);
        assert_eq!(ws.get(4, 1), &Cell::Num(3.0));
    }

    #[test]
    fn vba_conversions() {
        assert_eq!(crate::vba::to_date(&s("2025-01-10")).unwrap(), 45667.0);
        assert_eq!(crate::vba::to_date(&s("1/10/2025")).unwrap(), 45667.0);
        assert!(crate::vba::to_date(&s("nope")).is_err());
        assert_eq!(crate::vba::to_string(&Cell::Num(101.0)), "101");
        assert_eq!(crate::vba::to_double(&s(" 5 ")).unwrap(), 5.0);
        // review M1: CDbl raises Type mismatch / Overflow; never a non-finite Double
        for bad in ["inf", "NaN", "nan", "Infinity", "-inf", "1e400"] {
            assert!(crate::vba::to_double(&s(bad)).is_err(), "{bad}");
        }
    }
}
