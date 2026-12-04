//! UtiliKit build: touch-ups to a finished package, so PowerPoint shows what the editor shows.
//!
//! A comment is written once, as a modern comment: PowerPoint lists the flattened legacy copy as a
//! second comment. A chart written from the model gets light grid lines, the default text colour
//! and its numbers as an embedded workbook, so PowerPoint can edit its data.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use craft_xml::{El, Local};

const RELS_HEAD: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";
const XML_HEAD: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const GRID: &str = "<c:spPr><a:ln w=\"9525\" cap=\"flat\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"15000\"/><a:lumOff val=\"85000\"/></a:schemeClr></a:solidFill><a:round/></a:ln></c:spPr>";
const NO_LINE: &str = "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>";
const TEXT: &str = "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"1200\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/></a:schemeClr></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>";
const TICK_LABELS: &str = "<c:tickLblPos val=\"nextTo\"/>";
/// Most cells one chart's workbook holds.
const MAX_CELLS: usize = 200_000;

/// The package with the touch-ups, or as it was when there is nothing to do.
pub(crate) fn package(bytes: Vec<u8>) -> Vec<u8> {
    let Ok(pkg) = craft_opc::Package::open(&bytes, &craft_pptx::LIMITS) else { return bytes };
    let mut parts: BTreeMap<String, Vec<u8>> =
        pkg.names().filter_map(|n| pkg.get(n).map(|d| (n.to_string(), d.to_vec()))).collect();
    let comments = single_comments(&mut parts);
    let charts = charts(&mut parts);
    if !comments && !charts {
        return bytes;
    }
    let entries: Vec<(String, Vec<u8>)> = parts.into_iter().collect();
    craft_opc::zip_entries(&entries).unwrap_or(bytes)
}

/// `files` as one ZIP, for the downloads that hold several files.
pub fn zip_files(files: &[(String, Vec<u8>)]) -> Option<Vec<u8>> {
    craft_opc::zip_entries(files).ok()
}

fn text(parts: &BTreeMap<String, Vec<u8>>, name: &str) -> Option<String> {
    parts.get(name).and_then(|b| String::from_utf8(b.clone()).ok())
}

/// `xml` without the empty elements that start with `open` and that `drop` picks.
fn without(xml: &str, open: &str, drop: impl Fn(&str) -> bool) -> String {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(at) = rest.find(open) {
        let (before, tail) = rest.split_at(at);
        out.push_str(before);
        let Some(end) = tail.find("/>") else {
            out.push_str(tail);
            return out;
        };
        let (el, after) = tail.split_at(end + 2);
        if !drop(el) {
            out.push_str(el);
        }
        rest = after;
    }
    out.push_str(rest);
    out
}

/// Removes the legacy comment parts when the package carries the modern ones.
fn single_comments(parts: &mut BTreeMap<String, Vec<u8>>) -> bool {
    if !parts.keys().any(|n| n.starts_with("ppt/comments/modernComment")) {
        return false;
    }
    let legacy: Vec<String> =
        parts.keys().filter(|n| n.starts_with("ppt/comments/comment") || n.as_str() == "ppt/commentAuthors.xml").cloned().collect();
    if legacy.is_empty() {
        return false;
    }
    for n in &legacy {
        parts.remove(n);
    }
    let rels: Vec<String> = parts
        .keys()
        .filter(|n| (n.starts_with("ppt/slides/_rels/") || n.as_str() == "ppt/_rels/presentation.xml.rels") && n.ends_with(".rels"))
        .cloned()
        .collect();
    for n in rels {
        if let Some(xml) = text(parts, &n) {
            let kept = without(&xml, "<Relationship ", |el| {
                el.contains("officeDocument/2006/relationships/comments\"") || el.contains("officeDocument/2006/relationships/commentAuthors\"")
            });
            parts.insert(n, kept.into_bytes());
        }
    }
    if let Some(xml) = text(parts, "[Content_Types].xml") {
        let kept = without(&xml, "<Override ", |el| el.contains("\"/ppt/comments/comment") || el.contains("\"/ppt/commentAuthors.xml\""));
        parts.insert("[Content_Types].xml".into(), kept.into_bytes());
    }
    true
}

/// Finishes the charts written from the model: the ones without parts of their own.
fn charts(parts: &mut BTreeMap<String, Vec<u8>>) -> bool {
    let names: Vec<String> = parts.keys().filter(|n| n.starts_with("ppt/charts/chart") && n.ends_with(".xml")).cloned().collect();
    let mut any = false;
    let mut books = 0_u32;
    for name in names {
        let file = name.trim_start_matches("ppt/charts/").to_string();
        let rels = format!("ppt/charts/_rels/{file}.rels");
        let Some(xml) = text(parts, &name) else { continue };
        if parts.contains_key(&rels) || !xml.contains("<c:roundedCorners val=\"0\"/><c:style val=") || !xml.ends_with("</c:chartSpace>") {
            continue;
        }
        let book = workbook(&xml);
        let mut out = styled(&xml);
        if let Some(book) = book {
            books += 1;
            let target = format!("chartdata{books}.xlsx");
            out.insert_str(out.len() - "</c:chartSpace>".len(), "<c:externalData r:id=\"rId1\"><c:autoUpdate val=\"0\"/></c:externalData>");
            parts.insert(
                rels,
                format!("{RELS_HEAD}<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/package\" Target=\"../embeddings/{target}\"/></Relationships>").into_bytes(),
            );
            parts.insert(format!("ppt/embeddings/{target}"), book);
        }
        parts.insert(name, out.into_bytes());
        any = true;
    }
    if books > 0
        && let Some(xml) = text(parts, "[Content_Types].xml")
        && !xml.contains("Extension=\"xlsx\"")
    {
        let add = "<Default Extension=\"xlsx\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\"/><Override ";
        parts.insert("[Content_Types].xml".into(), xml.replacen("<Override ", add, 1).into_bytes());
    }
    any
}

/// A chart title's text properties, as PowerPoint writes them.
const TITLE: &str = "<a:p><a:pPr><a:defRPr sz=\"1400\" b=\"0\"><a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"65000\"/><a:lumOff val=\"35000\"/></a:schemeClr></a:solidFill><a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr></a:pPr><a:r><a:rPr lang=\"en-US\"/><a:t>";
const BARE_TITLE: &str = "<a:p><a:r><a:t>";

/// The chart part with the grid lines, axis lines and text this editor draws.
fn styled(xml: &str) -> String {
    let xml = xml.replace("<c:majorGridlines/>", &format!("<c:majorGridlines>{GRID}</c:majorGridlines>")).replace(BARE_TITLE, TITLE);
    let mut out = String::with_capacity(xml.len() + 2048);
    let mut pieces = xml.split(TICK_LABELS);
    let Some(first) = pieces.next() else { return xml.clone() };
    out.push_str(first);
    let mut seen = first;
    for piece in pieces {
        out.push_str(TICK_LABELS);
        if !piece.starts_with("<c:spPr>") {
            let value_axis = seen.rfind("<c:valAx>") > seen.rfind("<c:catAx>");
            out.push_str(if value_axis { NO_LINE } else { GRID });
        }
        out.push_str(piece);
        seen = piece;
    }
    if !out.ends_with("</c:txPr></c:chartSpace>") {
        out.insert_str(out.len() - "</c:chartSpace>".len(), TEXT);
    }
    out
}

fn column(c: u32) -> String {
    let (mut c, mut s) = (c, String::new());
    loop {
        s.insert(0, char::from(b'A' + u8::try_from(c % 26).unwrap_or(0)));
        if c < 26 {
            return s;
        }
        c = c / 26 - 1;
    }
}

fn escape(t: &str) -> String {
    t.chars()
        .filter(|c| !c.is_control() || *c == '\n' || *c == '\t')
        .map(|c| match c {
            '&' => "&amp;".to_string(),
            '<' => "&lt;".to_string(),
            '>' => "&gt;".to_string(),
            '"' => "&quot;".to_string(),
            c => c.to_string(),
        })
        .collect()
}

/// `Sheet1!$B$2:$B$9` → the sheet, the first cell (row, column from 0) and whether it runs down.
fn reference(f: &str) -> Option<(String, u32, u32, bool)> {
    let (sheet, range) = f.rsplit_once('!')?;
    let sheet = sheet.trim_matches('\'').replace("''", "'");
    let cell = |s: &str| -> Option<(u32, u32)> {
        let s = s.replace('$', "");
        let split = s.find(|c: char| c.is_ascii_digit())?;
        let (letters, digits) = s.split_at(split);
        let mut col = 0_u32;
        for b in letters.bytes() {
            if !b.is_ascii_alphabetic() || col > 16_384 {
                return None;
            }
            col = col * 26 + u32::from(b.to_ascii_uppercase() - b'A') + 1;
        }
        let row: u32 = digits.parse().ok()?;
        (col > 0 && row > 0).then(|| (row - 1, col - 1))
    };
    match range.split_once(':') {
        Some((a, b)) => {
            let ((r1, c1), (r2, c2)) = (cell(a)?, cell(b)?);
            (r1 == r2 || c1 == c2).then_some((sheet, r1, c1, c1 == c2))
        }
        None => cell(range).map(|(r, c)| (sheet, r, c, true)),
    }
}

enum Cell {
    Number(String),
    Text(String),
}

/// The chart's cached numbers and names as a workbook, laid out where its formulas point.
fn workbook(xml: &str) -> Option<Vec<u8>> {
    let root = craft_drawingml::xmlx::parse(xml.as_bytes()).ok()?;
    let mut sheet: Option<String> = None;
    let mut cells: BTreeMap<(u32, u32), Cell> = BTreeMap::new();
    let refs: Vec<&El> = root.descendants().filter(|e| matches!(e.local(), "strRef" | "numRef")).collect();
    for el in refs {
        let Some((name, row, col, down)) = el.child_text(Local("f")).and_then(|f| reference(&f)) else { continue };
        if *sheet.get_or_insert_with(|| name.clone()) != name {
            continue;
        }
        let Some(cache) = el.child(Local("numCache")).or_else(|| el.child(Local("strCache"))) else { continue };
        let numbers = cache.local() == "numCache";
        for pt in cache.children(Local("pt")) {
            let (Some(i), Some(v)) = (pt.attr_u32("idx"), pt.child_text(Local("v"))) else { continue };
            if i > 100_000 || cells.len() >= MAX_CELLS {
                continue;
            }
            let at = if down { (row + i, col) } else { (row, col + i) };
            let number = numbers && v.trim().parse::<f64>().is_ok_and(f64::is_finite);
            cells.insert(at, if number { Cell::Number(v.trim().to_string()) } else { Cell::Text(v.to_string()) });
        }
    }
    let sheet = sheet.filter(|_| !cells.is_empty())?;
    let mut rows: BTreeMap<u32, Vec<(u32, &Cell)>> = BTreeMap::new();
    for ((r, c), v) in &cells {
        rows.entry(*r).or_default().push((*c, v));
    }
    let mut data = format!("{XML_HEAD}<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>");
    for (r, list) in rows {
        let _ = write!(data, "<row r=\"{}\">", r + 1);
        for (c, v) in list {
            let at = format!("{}{}", column(c), r + 1);
            let _ = match v {
                Cell::Number(n) => write!(data, "<c r=\"{at}\"><v>{}</v></c>", escape(n)),
                Cell::Text(t) => write!(data, "<c r=\"{at}\" t=\"inlineStr\"><is><t xml:space=\"preserve\">{}</t></is></c>", escape(t)),
            };
        }
        data.push_str("</row>");
    }
    data.push_str("</sheetData></worksheet>");
    let part = |name: &str, body: String| (name.to_string(), body.into_bytes());
    let entries = vec![
        part(
            "[Content_Types].xml",
            format!("{XML_HEAD}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/><Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>"),
        ),
        part(
            "_rels/.rels",
            format!("{RELS_HEAD}<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"),
        ),
        part(
            "xl/workbook.xml",
            format!("{XML_HEAD}<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"{}\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>", escape(&sheet)),
        ),
        part(
            "xl/_rels/workbook.xml.rels",
            format!("{RELS_HEAD}<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>"),
        ),
        part("xl/worksheets/sheet1.xml", data),
    ];
    craft_opc::zip_entries(&entries).ok()
}
