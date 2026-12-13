//! VBA value semantics used by the macros (Variant -> Double/Date/String conversions, Excel sort order).
use crate::book::Cell;
use anyhow::{Result, bail};

pub fn is_blank_str(c: &Cell) -> bool {
    // `cell.Value <> ""` is False only for an empty cell or an empty string
    matches!(c, Cell::Empty) || matches!(c, Cell::Str(s) if s.is_empty())
}

/// Assigning a Variant to a Double (VBA `x = cell.Value`)
pub fn to_double(c: &Cell) -> Result<f64> {
    Ok(match c {
        Cell::Empty => 0.0,
        Cell::Num(v) | Cell::Date(v) => *v,
        Cell::Bool(b) => {
            if *b {
                -1.0
            } else {
                0.0
            }
        }
        Cell::Str(s) => match s.trim().parse::<f64>() {
            // CDbl: "1e400" overflows; "inf"/"NaN"/"Infinity" are not numbers to VBA.
            Ok(v) if v.is_infinite() && !s.to_ascii_lowercase().contains("inf") => {
                bail!("Overflow (cannot convert \"{s}\" to a number)")
            }
            Ok(v) if v.is_finite() => v,
            _ => bail!("Type mismatch (cannot convert \"{s}\" to a number)"),
        },
    })
    .and_then(|v: f64| {
        if v.is_finite() {
            Ok(v)
        } else {
            bail!("Type mismatch (non-finite number {v})")
        }
    })
}

fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146097 + doe - 719468
}

pub fn serial(y: i64, m: i64, d: i64, secs: f64) -> f64 {
    (days_from_civil(y, m, d) + 25569) as f64 + secs / 86400.0
}

/// Assigning a Variant to a Date (VBA CDate): numbers pass through; text accepts ISO and M/D/YYYY
pub fn to_date(c: &Cell) -> Result<f64> {
    match c {
        Cell::Str(s) => parse_date_text(s),
        Cell::Bool(_) => bail!("Type mismatch (cannot convert a Boolean to a date)"),
        other => to_double(other),
    }
}

fn parse_date_text(s: &str) -> Result<f64> {
    let t = s.trim();
    let (date, time) = match t.split_once([' ', 'T']) {
        Some((d, tm)) => (d, Some(tm)),
        None => (t, None),
    };
    let nums = |x: &str, sep: char| -> Option<Vec<i64>> {
        x.split(sep).map(|p| p.parse::<i64>().ok()).collect()
    };
    let (y, m, d) = if let Some(v) = nums(date, '-').filter(|v| v.len() == 3) {
        (v[0], v[1], v[2])
    } else if let Some(v) = nums(date, '/').filter(|v| v.len() == 3) {
        (v[2], v[0], v[1])
    } else {
        bail!("Type mismatch (cannot convert \"{s}\" to a date)");
    };
    if !(1..=12).contains(&m) || !(1..=31).contains(&d) {
        bail!("Type mismatch (cannot convert \"{s}\" to a date)");
    }
    let mut secs = 0.0;
    if let Some(tm) = time {
        let p: Vec<f64> = tm
            .split(':')
            .map(|x| x.parse::<f64>().unwrap_or(f64::NAN))
            .collect();
        if p.is_empty() || p.len() > 3 || p.iter().any(|x| x.is_nan()) {
            bail!("Type mismatch (cannot convert \"{s}\" to a date)");
        }
        secs = p[0] * 3600.0 + p.get(1).unwrap_or(&0.0) * 60.0 + p.get(2).unwrap_or(&0.0);
    }
    Ok(serial(y, m, d, secs))
}

/// Assigning a Variant to a String (VBA `x = cell.Value`)
pub fn to_string(c: &Cell) -> String {
    match c {
        Cell::Empty => String::new(),
        Cell::Str(s) => s.clone(),
        Cell::Num(v) => num_to_string(*v),
        Cell::Bool(b) => (if *b { "True" } else { "False" }).to_string(),
        Cell::Date(v) => num_to_string(*v),
    }
}

pub fn num_to_string(v: f64) -> String {
    if v == v.trunc() && v.abs() < 1e15 {
        format!("{}", v as i64)
    } else {
        format!("{v}")
    }
}

/// Excel ascending sort key: numbers < text (case-insensitive) < logicals < blanks last
pub fn sort_rank(c: &Cell) -> (u8, f64, String) {
    match c {
        Cell::Num(v) | Cell::Date(v) => (0, *v, String::new()),
        Cell::Str(s) if s.is_empty() => (3, 0.0, String::new()),
        Cell::Str(s) => (1, 0.0, s.to_lowercase()),
        Cell::Bool(b) => (2, f64::from(u8::from(*b)), String::new()),
        Cell::Empty => (3, 0.0, String::new()),
    }
}

pub fn cmp_cells(a: &Cell, b: &Cell) -> std::cmp::Ordering {
    let (ka, va, sa) = sort_rank(a);
    let (kb, vb, sb) = sort_rank(b);
    ka.cmp(&kb)
        .then(va.partial_cmp(&vb).unwrap_or(std::cmp::Ordering::Equal))
        .then(sa.cmp(&sb))
}

/// `Range.Value = <String>` on a General-format cell: Excel parses numeric-looking text into a number
/// (and "TRUE"/"FALSE" into a Boolean) instead of storing text. Verified against real Excel (tests/excel_com.ps1).
/// Dates, percentages, currency and thousands separators are also coerced by Excel but are not modelled here.
pub fn assign_str(s: &str) -> Cell {
    let t = s.trim();
    if t.eq_ignore_ascii_case("true") {
        return Cell::Bool(true);
    }
    if t.eq_ignore_ascii_case("false") {
        return Cell::Bool(false);
    }
    let numeric_start = t
        .chars()
        .next()
        .is_some_and(|c| c.is_ascii_digit() || matches!(c, '+' | '-' | '.'));
    match t.parse::<f64>() {
        Ok(v) if numeric_start && v.is_finite() => Cell::Num(v),
        _ => Cell::Str(s.to_string()),
    }
}
