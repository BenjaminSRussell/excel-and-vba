//! In-memory workbook model: read with calamine, write with rust_xlsxwriter.
//! Cell values are preserved; formulas are flattened to values and styles of untouched cells are not carried over.
use anyhow::{Context, Result, bail};
use calamine::{Data, Reader, Xlsx, open_workbook};
use rust_xlsxwriter::{Color, Format, Workbook};
use std::collections::HashMap;
use std::path::Path;

#[derive(Clone, Debug, PartialEq)]
pub enum Cell {
    Empty,
    Num(f64),
    /// Excel serial date (days since 1899-12-30, fractional = time of day)
    Date(f64),
    Str(String),
    Bool(bool),
}

#[derive(Clone, Debug, Default)]
pub struct Style {
    pub bold: bool,
    pub fill: Option<u32>,
}

#[derive(Clone, Debug)]
pub struct Sheet {
    pub name: String,
    /// rows[r][c], zero based; missing cells are Empty
    pub rows: Vec<Vec<Cell>>,
    pub styles: HashMap<(usize, usize), Style>,
    /// VBA `Columns("A:x").AutoFit` was applied to this sheet
    pub autofit: bool,
}

impl Sheet {
    pub fn new(name: &str) -> Self {
        Sheet {
            name: name.to_string(),
            rows: vec![],
            styles: HashMap::new(),
            autofit: false,
        }
    }

    /// 1-based, like VBA `Cells(r, c).Value`
    pub fn get(&self, r: usize, c: usize) -> &Cell {
        static EMPTY: Cell = Cell::Empty;
        self.rows
            .get(r - 1)
            .and_then(|row| row.get(c - 1))
            .unwrap_or(&EMPTY)
    }

    pub fn set(&mut self, r: usize, c: usize, v: Cell) {
        while self.rows.len() < r {
            self.rows.push(vec![]);
        }
        let row = &mut self.rows[r - 1];
        while row.len() < c {
            row.push(Cell::Empty);
        }
        row[c - 1] = v;
    }

    /// `Cells(Rows.Count, col).End(xlUp).Row`: last row with a non-empty cell in the column (1 if none)
    pub fn last_row(&self, c: usize) -> usize {
        (1..=self.rows.len())
            .rev()
            .find(|&r| *self.get(r, c) != Cell::Empty)
            .unwrap_or(1)
    }

    pub fn style_mut(&mut self, r: usize, c: usize) -> &mut Style {
        self.styles.entry((r - 1, c - 1)).or_default()
    }
}

#[derive(Clone, Debug, Default)]
pub struct Book {
    pub sheets: Vec<Sheet>,
}

impl Book {
    /// `Worksheets(name)` lookup (VBA sheet names are case-insensitive)
    pub fn find(&self, name: &str) -> Option<usize> {
        self.sheets
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(name))
    }

    pub fn add(&mut self, name: &str) -> usize {
        self.sheets.push(Sheet::new(name));
        self.sheets.len() - 1
    }

    pub fn read(path: &Path) -> Result<Book> {
        let mut wb: Xlsx<_> =
            open_workbook(path).with_context(|| format!("cannot open {}", path.display()))?;
        let mut book = Book::default();
        for name in wb.sheet_names() {
            let range = wb
                .worksheet_range(&name)
                .with_context(|| format!("cannot read sheet {name}"))?;
            let mut sheet = Sheet::new(&name);
            if let Some((r0, c0)) = range.start() {
                for (r, row) in range.rows().enumerate() {
                    for (c, d) in row.iter().enumerate() {
                        let cell = match d {
                            Data::Empty => continue,
                            Data::Int(i) => Cell::Num(*i as f64),
                            Data::Float(f) => Cell::Num(*f),
                            Data::String(s) => Cell::Str(s.clone()),
                            Data::Bool(b) => Cell::Bool(*b),
                            Data::DateTime(dt) => Cell::Date(dt.as_f64()),
                            Data::DateTimeIso(s) | Data::DurationIso(s) => Cell::Str(s.clone()),
                            Data::Error(e) => Cell::Str(format!("{e}")),
                        };
                        sheet.set(r0 as usize + r + 1, c0 as usize + c + 1, cell);
                    }
                }
            }
            book.sheets.push(sheet);
        }
        Ok(book)
    }

    pub fn write(&self, path: &Path) -> Result<()> {
        if self.sheets.is_empty() {
            bail!("workbook has no sheets");
        }
        let mut wb = Workbook::new();
        let date_fmt = Format::new().set_num_format("yyyy-mm-dd");
        let datetime_fmt = Format::new().set_num_format("yyyy-mm-dd hh:mm:ss");
        for s in &self.sheets {
            let ws = wb.add_worksheet();
            ws.set_name(&s.name)?;
            for (r, row) in s.rows.iter().enumerate() {
                for (c, cell) in row.iter().enumerate() {
                    let (r, c) = (r as u32, c as u16);
                    let st = s.styles.get(&(r as usize, c as usize));
                    let fmt = |base: Option<&Format>| -> Format {
                        let mut f = base.cloned().unwrap_or_default();
                        if let Some(st) = st {
                            if st.bold {
                                f = f.set_bold();
                            }
                            if let Some(rgb) = st.fill {
                                f = f.set_background_color(Color::RGB(rgb));
                            }
                        }
                        f
                    };
                    match cell {
                        Cell::Empty => {
                            if st.is_some() {
                                ws.write_blank(r, c, &fmt(None))?;
                            }
                        }
                        Cell::Num(v) => {
                            ws.write_number_with_format(r, c, *v, &fmt(None))?;
                        }
                        Cell::Date(v) => {
                            let base = if v.fract() == 0.0 {
                                &date_fmt
                            } else {
                                &datetime_fmt
                            };
                            ws.write_number_with_format(r, c, *v, &fmt(Some(base)))?;
                        }
                        Cell::Str(v) => {
                            ws.write_string_with_format(r, c, v, &fmt(None))?;
                        }
                        Cell::Bool(v) => {
                            ws.write_boolean_with_format(r, c, *v, &fmt(None))?;
                        }
                    }
                }
            }
            if s.autofit {
                ws.autofit();
            }
        }
        // write to a temp file then rename so an input workbook is never left half-written
        let tmp = path.with_extension("xlsx.tmp");
        wb.save(&tmp)
            .with_context(|| format!("cannot write {}", tmp.display()))?;
        std::fs::rename(&tmp, path)?;
        Ok(())
    }
}
