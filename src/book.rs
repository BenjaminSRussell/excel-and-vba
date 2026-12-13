//! In-memory workbook model: read with calamine, write back with umya-spreadsheet (everything untouched survives).
//! Cell values are preserved; formulas are flattened to values and styles of untouched cells are not carried over.
use crate::xlsx::{Package, SheetXml, Styles};
use anyhow::{Context, Result};
use calamine::{Data, Reader, Xlsx, open_workbook};
use std::collections::{HashMap, HashSet};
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
    /// sheets whose cells the macros may change (only these are diffed back into the workbook)
    pub touched: HashSet<String>,
    /// sheets cleared wholesale (VBA `Cells.Clear`)
    pub reset: HashSet<String>,
    /// sheet -> (first moved row, perm): after a sort, new row first+i came from old row first+perm[i] (formats move with it)
    pub perms: HashMap<String, (usize, Vec<usize>)>,
    /// (lower-case sheet, row, col) of cells that hold formulas in the source workbook
    pub formulas: HashSet<(String, usize, usize)>,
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

    /// Cells holding formulas in `path`.
    pub fn load_formulas(&mut self, path: &Path) -> Result<()> {
        let pkg = Package::open(path)?;
        for (name, part) in pkg.sheets()? {
            let sx = SheetXml::parse(
                &pkg.text(&part)
                    .with_context(|| format!("missing part {part}"))?,
            )?;
            for (rn, row) in &sx.rows {
                for (cn, cell) in &row.cells {
                    if cell.inner.contains("<f") {
                        self.formulas
                            .insert((name.to_lowercase(), *rn as usize, *cn as usize));
                    }
                }
            }
        }
        Ok(())
    }

    /// A model for a workbook that does not exist yet: what `Workbooks.Add` gives (one empty "Sheet1").
    pub fn blank() -> Book {
        let mut b = Book::default();
        b.add("Sheet1");
        b
    }

    /// Apply the macros' changes to the ORIGINAL package in place: untouched parts (other sheets, formulas, styles,
    /// defined names, shared strings, ...) are copied through byte-for-byte. `orig` is the model as first read.
    pub fn write_back(&self, src: Option<&Path>, orig: &Book, out: &Path) -> Result<()> {
        let mut pkg = match src {
            Some(p) => Package::open(p)?,
            None => Package::blank(),
        };
        let mut styles = Styles::new(
            pkg.text("xl/styles.xml")
                .context("workbook has no xl/styles.xml")?,
        );
        let mut paths = pkg.sheets()?;
        for s in &self.sheets {
            let found = paths
                .iter()
                .find(|(n, _)| n.eq_ignore_ascii_case(&s.name))
                .map(|(_, p)| p.clone());
            let existed = found.is_some();
            let part = match found {
                Some(p) => p,
                None => {
                    let p = pkg.add_sheet(&s.name)?;
                    paths.push((s.name.clone(), p.clone()));
                    p
                }
            };
            if existed && !self.touched.contains(&s.name) {
                continue;
            }
            let mut sx = SheetXml::parse(&pkg.text(&part).context("sheet part")?)?;
            let reset = self.reset.contains(&s.name);
            let mut o = if reset || !existed {
                Sheet::new(&s.name)
            } else {
                orig.find(&s.name)
                    .map(|i| orig.sheets[i].clone())
                    .unwrap_or_else(|| Sheet::new(&s.name))
            };
            if reset {
                sx.clear_all();
            }
            if let Some((first, perm)) = self.perms.get(&s.name) {
                sx.permute(*first as u32, perm, 1..=4);
                let snapshot = o.clone();
                for (i, &src_i) in perm.iter().enumerate() {
                    for c in 1..=4 {
                        o.set(first + i, c, snapshot.get(first + src_i, c).clone());
                    }
                }
            }
            let rows = s.rows.len().max(o.rows.len());
            let cols = s
                .rows
                .iter()
                .chain(o.rows.iter())
                .map(Vec::len)
                .max()
                .unwrap_or(0);
            for r in 1..=rows {
                for c in 1..=cols {
                    let nv = s.get(r, c);
                    if nv == o.get(r, c) {
                        continue;
                    }
                    sx.set_value(r as u32, c as u32, nv)?;
                    if let Cell::Date(v) = nv {
                        let cur = sx.style_of(r as u32, c as u32);
                        let nf = styles.numfmt_of(cur.unwrap_or(0))?;
                        if !(14..=22).contains(&nf) && !(45..=47).contains(&nf) {
                            let id = styles.derive(
                                cur,
                                false,
                                None,
                                Some(if v.fract() == 0.0 { 14 } else { 22 }),
                            )?;
                            sx.set_style(r as u32, c as u32, id);
                        }
                    }
                }
            }
            for (&(r, c), st) in &s.styles {
                let cur = sx.style_of(r as u32 + 1, c as u32 + 1);
                let id = styles.derive(
                    cur,
                    st.bold,
                    st.fill.map(|f| format!("{f:06X}")).as_deref(),
                    None,
                )?;
                sx.set_style(r as u32 + 1, c as u32 + 1, id);
            }
            pkg.put(&part, sx.render().into_bytes());
        }
        if styles.changed {
            pkg.put("xl/styles.xml", styles.xml.into_bytes());
        }
        pkg.save(out)
    }
}
