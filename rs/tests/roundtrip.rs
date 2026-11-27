//! cargo test --release : mở -> sửa bảng -> lưu, kiểm tra không mất dữ liệu.
use std::io::{Read, Write};
use std::process::Command;

fn run(args: &[&str]) -> (bool, String) {
    let o = Command::new(env!("CARGO_BIN_EXE_excel")).args(args).output().unwrap();
    let mut s = String::from_utf8(o.stdout).unwrap();
    s.push_str(&String::from_utf8_lossy(&o.stderr));
    (o.status.success(), s)
}

struct Book(String);

const STYLES: &str = r#"<styleSheet xmlns="m"><fonts count="2"><font><sz val="11"/></font><font><sz val="20"/><name val="Arial"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="2"><border/><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="1" fillId="0" borderId="1" applyNumberFormat="1"><alignment horizontal="center"/></xf></cellXfs></styleSheet>"#;

impl Book {
    fn new(name: &str, rows: &str, after: &str) -> Book {
        let path = format!("{}/{name}.xlsx", env!("CARGO_TARGET_TMPDIR"));
        let sheet = format!(
            r#"<worksheet xmlns="m"><sheetViews><sheetView workbookViewId="0"/></sheetViews><cols><col min="1" max="1" width="30"/></cols><sheetData>{rows}</sheetData>{after}<pageMargins left="1"/></worksheet>"#
        );
        let mut z = zip::ZipWriter::new(std::fs::File::create(&path).unwrap());
        for (n, body) in [
            ("[Content_Types].xml", r#"<Types><Override PartName="/xl/calcChain.xml" ContentType="c"/></Types>"#.to_string()),
            ("xl/workbook.xml", r#"<workbook xmlns:r="r"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#.to_string()),
            ("xl/_rels/workbook.xml.rels", r#"<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="calcChain.xml"/></Relationships>"#.to_string()),
            ("xl/calcChain.xml", "<calcChain/>".to_string()),
            ("xl/styles.xml", STYLES.to_string()),
            ("xl/sharedStrings.xml", "<sst><si><t>name</t></si><si><t>007</t></si></sst>".to_string()),
            ("xl/worksheets/sheet1.xml", sheet),
        ] {
            z.start_file(n, zip::write::FileOptions::default()).unwrap();
            z.write_all(body.as_bytes()).unwrap();
        }
        z.finish().unwrap();
        Book(path)
    }
    fn part(&self, name: &str) -> String {
        let mut z = zip::ZipArchive::new(std::fs::File::open(&self.0).unwrap()).unwrap();
        let mut s = String::new();
        if let Ok(mut f) = z.by_name(name) {
            f.read_to_string(&mut s).unwrap();
        }
        s
    }
    fn xml(&self) -> String {
        self.part("xl/worksheets/sheet1.xml")
    }
    fn table(&self) -> String {
        let (ok, o) = run(&["open", &self.0]);
        assert!(ok, "{o}");
        o.split("\n@@META@@").next().unwrap().to_string()
    }
    fn save(&self, table: &str) -> (bool, String) {
        let tmp = format!("{}.txt", self.0);
        std::fs::write(&tmp, table).unwrap();
        run(&["save", &self.0, &tmp])
    }
    fn edit(&self, from: &str, to: &str) {
        let t = self.table();
        assert!(t.contains(from), "{from:?} not in\n{t}");
        let (ok, o) = self.save(&t.replacen(from, to, 1));
        assert!(ok, "{o}");
    }
}

const ROWS: &str = r#"<row r="1" ht="40" customHeight="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" s="1"><v>45000</v></c><c r="B2"><f>A2*2</f><v>90000</v></c></row><row r="3"><c r="A3"><v>5</v></c><c r="B3"><f>VLOOKUP(A3,A1:B2,2)</f><v>77</v></c></row>"#;

#[test]
fn unchanged_save_does_not_touch_file() {
    let b = Book::new("same", ROWS, "");
    let before = std::fs::read(&b.0).unwrap();
    assert!(b.save(&b.table()).0);
    assert_eq!(before, std::fs::read(&b.0).unwrap());
}

#[test]
fn edit_keeps_sheet_and_types() {
    let b = Book::new("edit", ROWS, "");
    b.edit("45000", "50000");
    let x = b.xml();
    for keep in [
        r#"<cols><col min="1" max="1" width="30"/></cols>"#,
        "<sheetViews>",
        r#"<pageMargins left="1"/>"#,
        r#"ht="40" customHeight="1""#,
        r#"<c r="A1" t="s"><v>0</v></c>"#,
        r#"<c r="B1" t="s"><v>1</v></c>"#,
        r#"<c r="A2" s="1"><v>50000</v></c>"#,
        r#"<f>A2*2</f><v>100000</v>"#,
        r#"<f>VLOOKUP(A3,A1:B2,2)</f><v>77</v>"#,
    ] {
        assert!(x.contains(keep), "missing {keep}\n{x}");
    }
    assert!(b.part("xl/workbook.xml").contains("fullCalcOnLoad"));
    b.edit("| 5 ", "| 6.5 ");
    assert!(b.xml().contains(r#"<c r="A3"><v>6.5</v></c>"#), "{}", b.xml());
}

#[test]
fn save_output_is_next_buffer_and_keeps_formula() {
    let b = Book::new("twice", ROWS, "");
    let (ok, out) = b.save(&b.table().replace("45000", "50000"));
    assert!(ok, "{out}");
    let refreshed = out.split("\n@@META@@").next().unwrap();
    assert!(refreshed.contains("100000"), "{out}");
    assert!(b.save(refreshed).0);
    assert!(b.xml().contains("<f>A2*2</f><v>100000</v>"));
}

#[test]
fn delete_and_insert_rows_move_formulas_and_styles() {
    let b = Book::new("rows", ROWS, r#"<mergeCells count="1"><mergeCell ref="A3:A3"/></mergeCells>"#);
    let t = b.table();
    let mut lines: Vec<&str> = t.lines().collect();
    lines.drain(1..3); // xoá dòng 1 + viền
    assert!(b.save(&lines.join("\n")).0);
    let x = b.xml();
    assert!(x.contains(r#"<c r="A1" s="1"><v>45000</v></c>"#), "{x}");
    assert!(x.contains(r#"<c r="B1"><f>A1*2</f>"#), "{x}");
    assert!(x.contains("<f>VLOOKUP(A2,A1:B1,2)</f>"), "{x}");
    assert!(b.part("xl/calcChain.xml").is_empty());
    assert!(!b.part("[Content_Types].xml").contains("calcChain"));
    assert!(!b.part("xl/_rels/workbook.xml.rels").contains("calcChain"));
}

#[test]
fn special_characters_and_dash_cells() {
    let b = Book::new("pipe", r#"<row r="1"><c r="A1" t="inlineStr"><is><t>a|b</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>-</t></is></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>x
y</t></is></c></row>"#, "");
    let before = b.xml();
    assert!(b.save(&b.table()).0);
    assert_eq!(before, b.xml());
    b.edit("a\\|b", "a\\|c");
    let x = b.xml();
    assert!(x.contains(">a|c<") && x.contains(">-<") && x.contains(">x\ny<"), "{x}");
}

#[test]
fn shared_formula_survives_and_splits() {
    let rows = r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">A1+1</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>3</v></c></row>"#;
    let b = Book::new("shared", rows, "");
    b.edit("| 1 ", "| 9 ");
    let x = b.xml();
    assert!(x.contains("<f>A1+1</f><v>10</v>") && x.contains("<f>A2+1</f><v>3</v>"), "{x}");
}

#[test]
fn style_keeps_number_format_and_font() {
    let b = Book::new("style", ROWS, "");
    assert!(run(&["togglebold", &b.0, "A2"]).0);
    let s = b.part("xl/styles.xml");
    assert!(s.contains(r#"<font><b/><sz val="20"/><name val="Arial"/></font>"#), "{s}");
    assert!(s.contains(r#"<xf numFmtId="14" fontId="2" fillId="0" borderId="1" applyNumberFormat="1" applyFont="1"><alignment horizontal="center"/></xf>"#)
        || s.contains(r#"numFmtId="14" fontId="2""#), "{s}");
    assert!(b.xml().contains(r#"<c r="A2" s="2"><v>45000</v></c>"#), "{}", b.xml());
}

#[test]
fn refuses_to_wipe() {
    let b = Book::new("wipe", ROWS, "");
    let before = b.xml();
    assert!(!b.save("").0);
    assert!(!b.save("typed outside the table").0);
    assert_eq!(before, b.xml());
}

#[test]
fn new_file_works() {
    let path = format!("{}/new.xlsx", env!("CARGO_TARGET_TMPDIR"));
    std::fs::remove_file(&path).ok();
    let b = Book(path);
    b.table();
    assert!(b.save("| 10 | =A1*2 | 007 |").0);
    let x = b.xml();
    assert!(x.contains("<v>10</v>") && x.contains("<v>20</v>") && x.contains(">007<"), "{x}");
    assert!(run(&["merge", &b.0, "A1:B1"]).0);
    assert!(b.xml().contains(r#"<mergeCell ref="A1:B1"/>"#));
}

#[test]
fn deleting_end_of_range_shrinks_it() {
    let rows = r#"<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row><row r="4"><c r="A4"><f>SUM(A1:A3)</f><v>6</v></c></row><row r="9" ht="50" customHeight="1"/>"#;
    let b = Book::new("range", rows, "");
    // dòng 9 trống nhưng có định dạng; bảng chỉ cần tới dòng 4
    let t = b.table();
    let mut lines: Vec<&str> = t.lines().collect();
    lines.drain(5..7);
    let (ok, o) = b.save(&lines.join("\n"));
    assert!(ok, "{o}");
    let x = b.xml();
    assert!(x.contains("<f>SUM(A1:A2)</f><v>3</v>"), "{x}");
    assert!(x.contains(r#"<row r="8" ht="50" customHeight="1">"#), "{x}");
}

#[test]
fn refuses_row_without_closing_pipe() {
    let b = Book::new("open_row", ROWS, "");
    let before = b.xml();
    let t = b.table();
    let line = t.lines().nth(1).unwrap();
    assert!(!b.save(&t.replace(line, line.trim_end_matches('|'))).0);
    assert_eq!(before, b.xml());
}

#[test]
fn styles_are_registered_in_new_files() {
    let path = format!("{}/styled.xlsx", env!("CARGO_TARGET_TMPDIR"));
    std::fs::remove_file(&path).ok();
    let b = Book(path);
    b.table();
    assert!(run(&["togglebold", &b.0, "A1"]).0);
    assert!(b.part("[Content_Types].xml").contains("/xl/styles.xml"));
    assert!(b.part("xl/_rels/workbook.xml.rels").contains(r#"Target="styles.xml""#));
    assert!(run(&["addsheet", &b.0, "Two"]).0);
    assert!(run(&["delsheet", &b.0, "Two"]).0);
}
