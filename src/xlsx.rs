//! In-place OOXML editing: the .xlsx zip is opened, only the parts the macros change are rewritten
//! (touched sheet XML, styles.xml when new formats are needed, workbook parts when a sheet is added);
//! every other part is copied through byte-for-byte. Strings are written as inline strings so
//! sharedStrings.xml is never modified.
use anyhow::{Context, Result, anyhow, bail};
use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

pub type Attrs = Vec<(String, String)>;

pub fn esc(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

pub fn unesc(s: &str) -> String {
    s.replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&amp;", "&")
}

fn parse_attrs(tag: &str) -> Result<Attrs> {
    // tag: text between '<name' and '>' (may end with '/')
    let mut out = vec![];
    let b = tag.as_bytes();
    let mut i = 0;
    while i < b.len() {
        while i < b.len() && (b[i] as char).is_whitespace() {
            i += 1;
        }
        let s = i;
        while i < b.len() && b[i] != b'=' && !(b[i] as char).is_whitespace() && b[i] != b'/' {
            i += 1;
        }
        if i >= b.len() || b[i] != b'=' {
            i += 1;
            continue;
        }
        let key = tag[s..i].to_string();
        i += 1;
        let q = match b.get(i) {
            Some(&q @ (b'"' | b'\'')) => q,
            _ => bail!("malformed XML attribute {key:?}: value is not quoted"),
        };
        i += 1;
        let vs = i;
        while i < b.len() && b[i] != q {
            i += 1;
        }
        if i >= b.len() {
            bail!("malformed XML attribute {key:?}: unterminated value");
        }
        out.push((key, tag[vs..i].to_string()));
        i += 1;
    }
    Ok(out)
}

pub fn get<'a>(a: &'a Attrs, k: &str) -> Option<&'a str> {
    a.iter().find(|(n, _)| n == k).map(|(_, v)| v.as_str())
}

fn set_attr(a: &mut Attrs, k: &str, v: &str) {
    match a.iter_mut().find(|(n, _)| n == k) {
        Some(e) => e.1 = v.to_string(),
        None => a.push((k.to_string(), v.to_string())),
    }
}

fn attrs_to_string(a: &Attrs) -> String {
    a.iter().map(|(k, v)| format!(" {k}=\"{v}\"")).collect()
}

/// Child element type: (attrs, inner (None if self-closing), start, end)
type Child = (Attrs, Option<String>, usize, usize);

/// True if the byte after `<name` ends the element name (XML allows any whitespace before the attributes).
fn ends_name(b: Option<&u8>) -> bool {
    matches!(b, Some(c) if c.is_ascii_whitespace() || *c == b'>' || *c == b'/')
}

/// Top-level children named `name` inside `s`. Malformed XML is an error, never a panic.
fn children(s: &str, name: &str) -> Result<Vec<Child>> {
    let open = format!("<{name}");
    let close = format!("</{name}>");
    let mut out = vec![];
    let mut pos = 0;
    while let Some(rel) = s[pos..].find(&open) {
        let start = pos + rel;
        let after = start + open.len();
        if !ends_name(s.as_bytes().get(after)) {
            pos = after;
            continue;
        }
        let gt = after
            + s[after..]
                .find('>')
                .with_context(|| format!("malformed XML: unterminated <{name}> tag"))?;
        let selfclose = s.as_bytes()[gt - 1] == b'/';
        let attrs = parse_attrs(&s[after..if selfclose { gt - 1 } else { gt }])?;
        if selfclose {
            out.push((attrs, None, start, gt + 1));
            pos = gt + 1;
        } else {
            let ce = gt
                + 1
                + s[gt + 1..]
                    .find(&close)
                    .with_context(|| format!("malformed XML: missing {close}"))?;
            out.push((
                attrs,
                Some(s[gt + 1..ce].to_string()),
                start,
                ce + close.len(),
            ));
            pos = ce + close.len();
        }
    }
    Ok(out)
}

#[derive(Clone, Debug, Default)]
pub struct RawCell {
    pub attrs: Attrs, // without r
    pub inner: String,
}

#[derive(Clone, Debug, Default)]
pub struct RawRow {
    pub attrs: Attrs, // without r and spans
    pub cells: BTreeMap<u32, RawCell>,
}

pub fn col_to_num(letters: &str) -> u32 {
    letters
        .bytes()
        .fold(0, |a, b| a * 26 + u32::from(b - b'A') + 1)
}

pub fn num_to_col(mut n: u32) -> String {
    let mut s = vec![];
    while n > 0 {
        s.push(b'A' + ((n - 1) % 26) as u8);
        n = (n - 1) / 26;
    }
    s.reverse();
    String::from_utf8(s).unwrap()
}

fn split_ref(r: &str) -> Result<(u32, u32)> {
    let i = r.find(|c: char| c.is_ascii_digit()).unwrap_or(r.len());
    let letters = &r[..i];
    if letters.is_empty() || letters.len() > 3 || !letters.bytes().all(|b| b.is_ascii_uppercase()) {
        bail!("malformed cell reference {r:?}");
    }
    Ok((r[i..].parse().unwrap_or(0), col_to_num(letters)))
}

#[derive(Debug)]
pub struct SheetXml {
    pub head: String,
    pub tail: String,
    pub rows: BTreeMap<u32, RawRow>,
}

impl SheetXml {
    pub fn parse(xml: &str) -> Result<SheetXml> {
        let (head, data, tail) = match xml.find("<sheetData") {
            None => bail!("unsupported sheet XML (no <sheetData>)"),
            Some(s) => {
                let gt = s + xml[s..].find('>').context("unterminated <sheetData> tag")?;
                if xml.as_bytes()[gt - 1] == b'/' {
                    (
                        xml[..s].to_string(),
                        String::new(),
                        xml[gt + 1..].to_string(),
                    )
                } else {
                    let e = xml
                        .find("</sheetData>")
                        .context("unterminated <sheetData>")?;
                    (
                        xml[..s].to_string(),
                        xml[gt + 1..e].to_string(),
                        xml[e + "</sheetData>".len()..].to_string(),
                    )
                }
            }
        };
        let mut rows = BTreeMap::new();
        for (mut ra, inner, _, _) in children(&data, "row")? {
            let rn: u32 = get(&ra, "r")
                .and_then(|v| v.parse().ok())
                .context("row without r")?;
            ra.retain(|(k, _)| k != "r" && k != "spans");
            let mut row = RawRow {
                attrs: ra,
                cells: BTreeMap::new(),
            };
            if let Some(inner) = inner {
                for (mut ca, cinner, _, _) in children(&inner, "c")? {
                    let r = get(&ca, "r").context("cell without r")?.to_string();
                    ca.retain(|(k, _)| k != "r");
                    row.cells.insert(
                        split_ref(&r)?.1,
                        RawCell {
                            attrs: ca,
                            inner: cinner.unwrap_or_default(),
                        },
                    );
                }
            }
            rows.insert(rn, row);
        }
        Ok(SheetXml { head, tail, rows })
    }

    pub fn render(&self) -> String {
        let mut s = self.head.clone();
        s.push_str("<sheetData>");
        for (rn, row) in &self.rows {
            s.push_str(&format!("<row r=\"{rn}\"{}", attrs_to_string(&row.attrs)));
            if row.cells.is_empty() {
                s.push_str("/>");
                continue;
            }
            s.push('>');
            for (cn, cell) in &row.cells {
                let r = format!("{}{rn}", num_to_col(*cn));
                if cell.inner.is_empty() {
                    s.push_str(&format!("<c r=\"{r}\"{}/>", attrs_to_string(&cell.attrs)));
                } else {
                    s.push_str(&format!(
                        "<c r=\"{r}\"{}>{}</c>",
                        attrs_to_string(&cell.attrs),
                        cell.inner
                    ));
                }
            }
            s.push_str("</row>");
        }
        s.push_str("</sheetData>");
        s.push_str(&self.tail);
        s
    }

    pub fn cell_mut(&mut self, r: u32, c: u32) -> &mut RawCell {
        self.rows.entry(r).or_default().cells.entry(c).or_default()
    }

    pub fn style_of(&self, r: u32, c: u32) -> Option<u32> {
        self.rows
            .get(&r)?
            .cells
            .get(&c)
            .and_then(|x| get(&x.attrs, "s"))
            .and_then(|v| v.parse().ok())
    }

    pub fn set_style(&mut self, r: u32, c: u32, s: u32) {
        set_attr(&mut self.cell_mut(r, c).attrs, "s", &s.to_string());
    }

    pub fn clear_all(&mut self) {
        self.rows.clear();
    }

    /// Replace the value of a cell, keeping its style (VBA `.Value =` keeps formatting).
    pub fn set_value(&mut self, r: u32, c: u32, v: &crate::book::Cell) -> Result<()> {
        use crate::book::Cell;
        if let Cell::Num(n) | Cell::Date(n) = v
            && !n.is_finite()
        {
            // <v>inf</v> / <v>NaN</v> is not a valid xsd:double; Excel would "repair" the file.
            anyhow::bail!("refusing to write non-finite number {n} to row {r}, column {c}");
        }
        let cell = self.cell_mut(r, c);
        cell.attrs.retain(|(k, _)| k == "s");
        cell.inner = match v {
            Cell::Empty => String::new(),
            Cell::Num(n) | Cell::Date(n) => format!("<v>{n}</v>"),
            Cell::Bool(b) => {
                cell.attrs.push(("t".into(), "b".into()));
                format!("<v>{}</v>", u8::from(*b))
            }
            Cell::Str(s) => {
                cell.attrs.push(("t".into(), "inlineStr".into()));
                format!("<is><t xml:space=\"preserve\">{}</t></is>", esc(s))
            }
        };
        Ok(())
    }

    /// Move the A..D cells of rows first..first+perm.len(): new row first+i takes old row first+perm[i] (incl. formats).
    pub fn permute(&mut self, first: u32, perm: &[usize], cols: std::ops::RangeInclusive<u32>) {
        let old: Vec<Vec<Option<RawCell>>> = perm
            .iter()
            .map(|&p| {
                cols.clone()
                    .map(|c| {
                        self.rows
                            .get(&(first + p as u32))
                            .and_then(|r| r.cells.get(&c))
                            .cloned()
                    })
                    .collect()
            })
            .collect();
        for (i, row) in old.into_iter().enumerate() {
            for (j, c) in cols.clone().enumerate() {
                let r = self.rows.entry(first + i as u32).or_default();
                match &row[j] {
                    Some(cell) => {
                        r.cells.insert(c, cell.clone());
                    }
                    None => {
                        r.cells.remove(&c);
                    }
                }
            }
        }
    }
}

/// styles.xml editor: appends fonts/fills/xfs, never rewrites existing ones.
pub struct Styles {
    pub xml: String,
    cache: BTreeMap<(u32, bool, Option<String>, Option<u32>), u32>,
    pub changed: bool,
}

impl Styles {
    pub fn new(xml: String) -> Self {
        Styles {
            xml,
            cache: BTreeMap::new(),
            changed: false,
        }
    }

    fn section(&self, name: &str) -> Option<(usize, usize, usize, usize)> {
        // (open tag start, inner start, inner end, close end)
        let open = format!("<{name}");
        let mut pos = 0;
        while let Some(rel) = self.xml[pos..].find(&open) {
            let s = pos + rel;
            let a = s + open.len();
            if ends_name(self.xml.as_bytes().get(a)) && self.xml.as_bytes().get(a) != Some(&b'/') {
                let gt = a + self.xml[a..].find('>')?;
                if self.xml.as_bytes()[gt - 1] == b'/' {
                    return Some((s, gt + 1, gt + 1, gt + 1));
                }
                let close = format!("</{name}>");
                let ce = gt + 1 + self.xml[gt + 1..].find(&close)?;
                return Some((s, gt + 1, ce, ce + close.len()));
            }
            pos = a;
        }
        None
    }

    fn items(&self, name: &str, child: &str) -> Result<Vec<String>> {
        Ok(match self.section(name) {
            Some((_, i0, i1, _)) => children(&self.xml[i0..i1], child)
                .with_context(|| format!("styles.xml <{name}>"))?
                .into_iter()
                .map(|(_, _, s, e)| self.xml[i0..i1][s..e].to_string())
                .collect(),
            None => vec![],
        })
    }

    /// append one child element to section `name`, updating its count; returns the new index
    fn append(&mut self, name: &str, child_xml: &str, child: &str) -> Result<u32> {
        let idx = self.items(name, child)?.len() as u32;
        let (s, i0, i1, ce) = match self.section(name) {
            Some(x) => x,
            None => bail!("styles.xml has no <{name}>"),
        };
        if i0 == i1 && ce == i0 {
            // self-closing section: expand
            let head = self.xml[s..i0].trim_end_matches("/>").to_string();
            let new = format!("{}>{}</{name}>", head, child_xml);
            self.xml.replace_range(s..i0, &new);
        } else {
            self.xml.insert_str(i1, child_xml);
        }
        // fix count attribute
        let (s, i0, ..) = self.section(name).unwrap();
        let tag = self.xml[s..i0].to_string();
        let newtag = if let Some(p) = tag.find("count=\"") {
            let q = tag[p + 7..].find('"').unwrap() + p + 7;
            format!("{}{}{}", &tag[..p + 7], idx + 1, &tag[q..])
        } else {
            tag.replacen(
                &format!("<{name}"),
                &format!("<{name} count=\"{}\"", idx + 1),
                1,
            )
        };
        self.xml.replace_range(s..i0, &newtag);
        self.changed = true;
        Ok(idx)
    }

    /// Clone cell format `base` (None = default) with optional bold, solid fill (RGB hex) and number-format id.
    pub fn derive(
        &mut self,
        base: Option<u32>,
        bold: bool,
        fill: Option<&str>,
        numfmt: Option<u32>,
    ) -> Result<u32> {
        let key = (
            base.unwrap_or(u32::MAX),
            bold,
            fill.map(String::from),
            numfmt,
        );
        if let Some(&v) = self.cache.get(&key) {
            return Ok(v);
        }
        let xfs = self.items("cellXfs", "xf")?;
        let base_xf = base
            .and_then(|b| xfs.get(b as usize).cloned())
            .unwrap_or_else(|| {
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>".into()
            });
        let ch = children(&base_xf, "xf")?
            .into_iter()
            .next()
            .ok_or_else(|| anyhow!("bad xf"))?;
        let mut attrs = ch.0.clone();
        let inner = ch.1.clone();
        if bold {
            let fid: usize = get(&attrs, "fontId")
                .and_then(|v| v.parse().ok())
                .unwrap_or(0);
            let fonts = self.items("fonts", "font")?;
            let font = fonts
                .get(fid)
                .cloned()
                .unwrap_or_else(|| "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>".into());
            let newfont = if font.contains("<b/>") || font.contains("<b ") {
                font
            } else if let Some(p) = font.find('>') {
                format!("{}<b/>{}", &font[..=p], &font[p + 1..])
            } else {
                font
            };
            let nf = self.append("fonts", &newfont, "font")?;
            set_attr(&mut attrs, "fontId", &nf.to_string());
            set_attr(&mut attrs, "applyFont", "1");
        }
        if let Some(rgb) = fill {
            let f = format!(
                "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF{rgb}\"/><bgColor indexed=\"64\"/></patternFill></fill>"
            );
            let nf = self.append("fills", &f, "fill")?;
            set_attr(&mut attrs, "fillId", &nf.to_string());
            set_attr(&mut attrs, "applyFill", "1");
        }
        if let Some(n) = numfmt {
            set_attr(&mut attrs, "numFmtId", &n.to_string());
            set_attr(&mut attrs, "applyNumberFormat", "1");
        }
        let xf = match inner {
            Some(i) => format!("<xf{}>{i}</xf>", attrs_to_string(&attrs)),
            None => format!("<xf{}/>", attrs_to_string(&attrs)),
        };
        let idx = self.append("cellXfs", &xf, "xf")?;
        self.cache.insert(key, idx);
        Ok(idx)
    }

    pub fn numfmt_of(&self, s: u32) -> Result<u32> {
        let xf = match self.items("cellXfs", "xf")?.get(s as usize) {
            Some(x) => children(x, "xf")?.into_iter().next(),
            None => None,
        };
        Ok(xf
            .and_then(|c| get(&c.0, "numFmtId").and_then(|v| v.parse().ok()))
            .unwrap_or(0))
    }
}

pub struct Package {
    pub parts: Vec<(String, Vec<u8>)>,
}

impl Package {
    pub fn open(path: &std::path::Path) -> Result<Package> {
        let f =
            std::fs::File::open(path).with_context(|| format!("cannot open {}", path.display()))?;
        let mut z = zip::ZipArchive::new(f).context("not a valid .xlsx (zip) file")?;
        let mut parts = vec![];
        for i in 0..z.len() {
            let mut e = z.by_index(i)?;
            if e.is_dir() {
                continue;
            }
            let mut b = vec![];
            e.read_to_end(&mut b)?;
            parts.push((e.name().map(|n| n.to_string())?, b));
        }
        Ok(Package { parts })
    }

    pub fn text(&self, name: &str) -> Option<String> {
        self.parts
            .iter()
            .find(|(n, _)| n == name)
            .map(|(_, b)| String::from_utf8_lossy(b).into_owned())
    }

    pub fn put(&mut self, name: &str, data: Vec<u8>) {
        match self.parts.iter_mut().find(|(n, _)| n == name) {
            Some(p) => p.1 = data,
            None => self.parts.push((name.to_string(), data)),
        }
    }

    pub fn save(&self, path: &std::path::Path) -> Result<()> {
        let mut buf = Cursor::new(vec![]);
        {
            let mut z = zip::ZipWriter::new(&mut buf);
            let opts = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Deflated);
            for (n, b) in &self.parts {
                z.start_file(n.as_str(), opts)?;
                z.write_all(b)?;
            }
            z.finish()?;
        }
        let tmp = path.with_extension("xlsx.tmp");
        // Write a sibling temp file and rename only on success, so the workbook is never half-written.
        let res = std::fs::write(&tmp, buf.into_inner()).and_then(|()| std::fs::rename(&tmp, path));
        if res.is_err() {
            let _ = std::fs::remove_file(&tmp);
        }
        res.with_context(|| format!("cannot write {}", path.display()))
    }

    /// sheet name -> part path, in workbook order
    pub fn sheets(&self) -> Result<Vec<(String, String)>> {
        let wb = self.text("xl/workbook.xml").context("no xl/workbook.xml")?;
        let rels = self
            .text("xl/_rels/workbook.xml.rels")
            .context("no workbook rels")?;
        let rel: Vec<(String, String)> = children(&rels, "Relationship")?
            .into_iter()
            .filter_map(|(a, ..)| {
                Some((get(&a, "Id")?.to_string(), get(&a, "Target")?.to_string()))
            })
            .collect();
        let sheets = children(&wb, "sheets")?
            .into_iter()
            .next()
            .and_then(|x| x.1)
            .unwrap_or_default();
        let mut out = vec![];
        for (a, ..) in children(&sheets, "sheet")? {
            let name = unesc(get(&a, "name").context("sheet name")?);
            let rid = a
                .iter()
                .find(|(k, _)| k.ends_with("id") && k != "sheetId")
                .map(|(_, v)| v.clone())
                .context("sheet r:id")?;
            let target = rel
                .iter()
                .find(|(i, _)| *i == rid)
                .map(|(_, t)| t.clone())
                .context("sheet rel")?;
            let path = if let Some(t) = target.strip_prefix('/') {
                t.to_string()
            } else {
                format!("xl/{target}")
            };
            out.push((name, path));
        }
        Ok(out)
    }

    /// Register a new empty worksheet; returns its part path.
    pub fn add_sheet(&mut self, name: &str) -> Result<String> {
        let mut n = 1;
        while self
            .parts
            .iter()
            .any(|(p, _)| p == &format!("xl/worksheets/sheet{n}.xml"))
        {
            n += 1;
        }
        let path = format!("xl/worksheets/sheet{n}.xml");
        self.put(&path, br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>"#.to_vec());
        let mut wb = self.text("xl/workbook.xml").context("workbook.xml")?;
        let mut rels = self.text("xl/_rels/workbook.xml.rels").context("rels")?;
        let ids: Vec<u32> = children(&rels, "Relationship")?
            .iter()
            .filter_map(|(a, ..)| get(a, "Id")?.strip_prefix("rId")?.parse().ok())
            .collect();
        let rid = format!("rId{}", ids.iter().max().unwrap_or(&0) + 1);
        let sheets = children(&wb, "sheets")?
            .into_iter()
            .next()
            .and_then(|x| x.1)
            .unwrap_or_default();
        let sid = children(&sheets, "sheet")?
            .iter()
            .filter_map(|(a, ..)| get(a, "sheetId")?.parse::<u32>().ok())
            .max()
            .unwrap_or(0)
            + 1;
        let rprefix = wb.find("xmlns:r=").map_or("r", |_| "r");
        let el = format!(
            "<sheet name=\"{}\" sheetId=\"{sid}\" {rprefix}:id=\"{rid}\"/>",
            esc(name)
        );
        let p = wb.find("</sheets>").context("</sheets>")?;
        wb.insert_str(p, &el);
        rels.insert_str(rels.rfind("</Relationships>").context("rels end")?, &format!("<Relationship Id=\"{rid}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet{n}.xml\"/>"));
        self.put("xl/workbook.xml", wb.into_bytes());
        self.put("xl/_rels/workbook.xml.rels", rels.into_bytes());
        let mut ct = self.text("[Content_Types].xml").context("content types")?;
        ct.insert_str(ct.rfind("</Types>").context("types end")?, &format!("<Override PartName=\"/{path}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"));
        self.put("[Content_Types].xml", ct.into_bytes());
        Ok(path)
    }

    /// A minimal workbook with one empty sheet "Sheet1" (what Excel's Workbooks.Add starts from).
    pub fn blank() -> Package {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let h = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
        let parts: Vec<(&str, String)> = vec![
            (
                "[Content_Types].xml",
                format!(
                    r#"{h}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#
                ),
            ),
            (
                "_rels/.rels",
                format!(
                    r#"{h}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rn}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
                ),
            ),
            (
                "xl/workbook.xml",
                format!(
                    r#"{h}<workbook xmlns="{ns}" xmlns:r="{rn}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
                ),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                format!(
                    r#"{h}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rn}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rn}/styles" Target="styles.xml"/></Relationships>"#
                ),
            ),
            (
                "xl/worksheets/sheet1.xml",
                format!(r#"{h}<worksheet xmlns="{ns}"><sheetData/></worksheet>"#),
            ),
            (
                "xl/styles.xml",
                format!(
                    r#"{h}<styleSheet xmlns="{ns}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#
                ),
            ),
        ];
        Package {
            parts: parts
                .into_iter()
                .map(|(n, s)| (n.to_string(), s.into_bytes()))
                .collect(),
        }
    }
}

#[cfg(test)]
mod review_low_tests {
    use super::*;

    /// Review L1: any XML whitespace after the tag name is valid; such rows/cells must survive a rewrite.
    #[test]
    fn whitespace_after_tag_name_keeps_rows_and_cells() {
        let xml = "<worksheet><sheetData><row\n r=\"1\"><c\tr=\"A1\" t=\"n\"><v>1</v></c><c\r\nr=\"B1\"><f>A1+1</f></c></row><row\tr=\"2\"/></sheetData></worksheet>";
        let sx = SheetXml::parse(xml).unwrap();
        assert_eq!(sx.rows.keys().copied().collect::<Vec<_>>(), vec![1, 2]);
        assert_eq!(sx.rows[&1].cells.len(), 2);
        let out = sx.render();
        assert!(out.contains("<c r=\"A1\" t=\"n\"><v>1</v></c>"), "{out}");
        assert!(out.contains("<c r=\"B1\"><f>A1+1</f></c>"), "{out}");
        let mut st = Styles::new(
            "<styleSheet><cellXfs\ncount=\"1\"><xf numFmtId=\"14\"/></cellXfs></styleSheet>".into(),
        );
        assert_eq!(st.numfmt_of(0).unwrap(), 14);
        assert_eq!(st.derive(Some(0), false, None, Some(22)).unwrap(), 1);
    }

    /// Review L2: malformed-but-parseable XML must be an error, not a panic.
    #[test]
    fn malformed_xml_errors_instead_of_panicking() {
        for xml in [
            "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"</row></sheetData></worksheet>",
            "<worksheet><sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></row></sheetData></worksheet>",
            "<worksheet><sheetData><row r=\"1\"><c r=/></row></sheetData></worksheet>",
            "<worksheet><sheetData><row r=\"1\"><c r=\"@1\"/></row></sheetData></worksheet>",
            "<worksheet><sheetData><row r=\"1\"><c r=\"a1\"/></row></sheetData></worksheet>",
            "<worksheet><sheetData",
        ] {
            let r = std::panic::catch_unwind(|| SheetXml::parse(xml).is_err());
            assert!(matches!(r, Ok(true)), "{xml:?} -> {r:?}");
        }
        let st = Styles::new(
            "<styleSheet><cellXfs count=\"1\"><xf numFmtId=\"14\"</cellXfs></styleSheet>".into(),
        );
        let r = std::panic::catch_unwind(|| st.numfmt_of(0).is_err());
        assert!(matches!(r, Ok(true)), "{r:?}");
    }
}
