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

#[test]
fn refuses_column_insert_and_delete() {
    let b = Book::new("cols", ROWS, "");
    let before = b.xml();
    let t = b.table();
    let edit = |f: &dyn Fn(&mut Vec<&str>)| {
        t.lines().map(|l| if l.starts_with('|') { let mut c: Vec<&str> = l.split('|').collect(); f(&mut c); c.join("|") } else { l.to_string() }).collect::<Vec<_>>().join("\n")
    };
    assert!(!b.save(&edit(&|c| c.insert(2, " new "))).0);
    assert!(!b.save(&edit(&|c| { c.remove(1); })).0);
    assert_eq!(before, b.xml());
    // thêm cột ở cuối vẫn được
    assert!(b.save(&edit(&|c| c.insert(c.len() - 1, " z "))).0);
}

#[test]
fn huge_range_and_symlink_and_mode() {
    use std::os::unix::fs::PermissionsExt;
    let rows = r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUM(C1:ZZ200000)</f><v>0</v></c></row>"#;
    let b = Book::new("huge", rows, "");
    std::fs::set_permissions(&b.0, std::fs::Permissions::from_mode(0o600)).unwrap();
    let link = format!("{}.link.xlsx", b.0);
    std::fs::remove_file(&link).ok();
    std::os::unix::fs::symlink(&b.0, &link).unwrap();
    let l = Book(link.clone());
    l.edit("| 1 ", "| 2 ");
    assert!(std::fs::symlink_metadata(&link).unwrap().file_type().is_symlink());
    assert_eq!(std::fs::metadata(&b.0).unwrap().permissions().mode() & 0o777, 0o600);
    assert!(b.xml().contains("<v>2</v>"));
}

// ---- hồi quy cho đợt review ----

fn num(n: u32, v: &str) -> String {
    format!(r#"<row r="{n}"><c r="A{n}"><v>{v}</v></c></row>"#)
}

/// File mới, lưu 1 bảng, trả về sheet XML.
fn fresh(name: &str, table: &str) -> (Book, String) {
    let path = format!("{}/{name}.xlsx", env!("CARGO_TARGET_TMPDIR"));
    std::fs::remove_file(&path).ok();
    let b = Book(path);
    b.table();
    let (ok, o) = b.save(table);
    assert!(ok, "{o}");
    let x = b.xml();
    (b, x)
}

fn has(x: &str, wanted: &[&str]) {
    for w in wanted {
        assert!(x.contains(w), "missing {w}\n{x}");
    }
}

#[test]
fn new_formulas_with_empty_or_unsupported_result_are_kept() {
    let (_, x) = fresh("empty_formula", r#"| =Z1 | ="" | =IF(1>2,5,"") | =LOG10(100) | =ATAN2(1,1) |"#);
    has(&x, &["<f>Z1</f><v>0</v>", "<f>\"\"</f>", "<f>IF(1&gt;2,5,\"\")</f>", "<f>LOG10(100)</f>", "<f>ATAN2(1,1)</f>"]);
}

#[test]
fn row_shift_only_touches_real_refs() {
    let f = "Sheet2!A1*1E5+'Q1 data'!B2+SUM(Table1[Col1])+A2+LOG10(A2)";
    let rows = format!(r#"{}<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f>{f}</f><v>1</v></c></row>"#, num(1, "1"));
    let b = Book::new("refs", &rows, "");
    let t = b.table();
    let mut lines: Vec<&str> = t.lines().collect();
    let blank = lines[1].replace('1', " ");
    lines.splice(1..1, [blank.as_str(), lines[0]]);
    assert!(b.save(&lines.join("\n")).0);
    has(&b.xml(), &["<f>Sheet2!A1*1E5+'Q1 data'!B2+SUM(Table1[Col1])+A3+LOG10(A3)</f>"]);
}

#[test]
fn deleted_single_ref_becomes_ref_error() {
    let rows = format!(r#"{}{}<row r="3"><c r="A3"><f>A1+1</f><v>2</v></c></row>"#, num(1, "1"), num(2, "2"));
    let b = Book::new("referr", &rows, "");
    let t = b.table();
    let mut lines: Vec<&str> = t.lines().collect();
    lines.drain(1..3);
    assert!(b.save(&lines.join("\n")).0);
    has(&b.xml(), &[r#"t="e"><f>#REF!+1</f><v>#REF!</v>"#]);
}

#[test]
fn moving_array_formula_is_refused() {
    let rows = format!(r#"{}<row r="2"><c r="A2"><f t="array" ref="A2">SUM(A1:A1*2)</f><v>2</v></c></row>"#, num(1, "1"));
    let b = Book::new("array", &rows, "");
    let before = b.xml();
    let t = b.table();
    let mut lines: Vec<&str> = t.lines().collect();
    lines.drain(1..3);
    let (ok, o) = b.save(&lines.join("\n"));
    assert!(!ok && o.contains("array formula"), "{o}");
    assert_eq!(before, b.xml());
    assert!(run(&["togglebold", &b.0, "A2"]).0);
    has(&b.xml(), &[r#"<f t="array" ref="A2">SUM(A1:A1*2)</f>"#]);
}

#[test]
fn multiline_formula_unchanged_in_formula_mode() {
    let b = Book::new("multi", "<row r=\"1\"><c r=\"A1\"><f>1+\n2</f><v>3</v></c></row>", "");
    let (_, out) = run(&["open", &b.0, "", "1"]);
    let before = b.xml();
    assert!(b.save(out.split("\n@@META@@").next().unwrap()).0);
    assert_eq!(before, b.xml());
}

#[test]
fn merge_drops_hidden_formula_and_rejects_hidden_input() {
    let (b, _) = fresh("merge_f", "| 1 | =A1+1 |\n| =B1 | 2 |");
    assert!(run(&["merge", &b.0, "A1:B1"]).0);
    has(&b.xml(), &[r#"<mergeCell ref="A1:B1"/>"#]);
    assert!(!b.xml().contains("A1+1"), "{}", b.xml());
    let (b, _) = fresh("merge_v", "| top | x |\n| | y |");
    assert!(run(&["merge", &b.0, "A1:A2"]).0);
    let before = b.xml();
    let t = b.table();
    let mut lines: Vec<String> = t.lines().map(str::to_string).collect();
    lines[3] = lines[3].replacen("     ", "  z  ", 1);
    let (ok, o) = b.save(&lines.join("\n"));
    assert!(!ok && o.contains("merged cell"), "{o}");
    assert_eq!(before, b.xml());
}

#[test]
fn semantics_match_excel() {
    let (_, x) = fresh(
        "semantics",
        r#"| '10 | =SUM(A1) | =2^3^2 | ="1"=1 | =AND(1/0,TRUE) | =ROUND("a",1) | ="a""b" | =1+2) | =IFERROR(1/0,7) | =IFERROR(VLOOKUP(1,A1,1),7) | =_xlfn.CONCAT("a") | =CONCAT("b") |"#,
    );
    has(&x, &[
        r#"t="inlineStr"><is><t xml:space="preserve">10</t>"#,
        "<f>SUM(A1)</f><v>0</v>",
        "<f>2^3^2</f><v>64</v>",
        r#"<f>"1"=1</f><v>0</v>"#,
        r#"t="e"><f>AND(1/0,TRUE)</f><v>#DIV/0!</v>"#,
        r##"<f>ROUND("a",1)</f><v>#VALUE!</v>"##,
        r#"<f>"a""b"</f><v>a"b</v>"#,
        "<f>1+2)</f><v>#NAME?</v>",
        "<f>IFERROR(1/0,7)</f><v>7</v>",
        "<f>IFERROR(VLOOKUP(1,A1,1),7)</f><v>#NAME?</v>",
        r#"<f>_xlfn.CONCAT("b")</f><v>b</v>"#,
    ]);
}

#[test]
fn unsupported_formula_feeds_cached_value_and_precision_is_kept() {
    let rows = r#"<row r="1"><c r="A1"><f>Sheet2!A1</f><v>100</v></c><c r="B1"><f>MAX(A1,5)</f><v>100</v></c><c r="C1"><f>COUNT(A1)</f><v>1</v></c><c r="D1"><f>1/3</f><v>0.33333333333333331</v></c><c r="E1"><f>1E-12+0</f><v>9.9999999999999998E-13</v></c><c r="F1"><v>1</v></c></row>"#;
    let b = Book::new("cached", rows, "");
    let before = std::fs::read(&b.0).unwrap();
    assert!(b.save(&b.table()).0);
    assert_eq!(before, std::fs::read(&b.0).unwrap(), "{}", b.xml());
}

#[test]
fn typed_input_is_normalized() {
    let (_, x) = fresh("input", "| .5 | +5 | true | '007 | -.25 |");
    has(&x, &["<v>0.5</v>", r#"<c r="B1"><v>5</v>"#, r#"t="b"><v>1</v>"#, ">007<", "<v>-0.25</v>"]);
}

#[test]
fn control_chars_and_nan_text_stay_valid() {
    let (_, x) = fresh("ctrl", "| a\u{1}b | =\"nan\" |");
    has(&x, &[">ab<", r#"t="str"><f>"nan"</f><v>nan</v>"#]);
}

#[test]
fn long_dependency_chain_and_large_edit_finish() {
    const N: u32 = 20_000;
    let mut rows: String = (1..N)
        .map(|i| format!(r#"<row r="{i}"><c r="A{i}"><f>A{}+1</f><v>0</v></c></row>"#, i + 1))
        .collect();
    rows.push_str(&num(N, "1"));
    let b = Book::new("chain", &rows, "");
    let t = b.table();
    let mut lines: Vec<String> = t.lines().map(str::to_string).collect();
    let last = lines.len() - 2;
    lines[1] = "| first |".into();
    lines[last] = "| 5 |".into();
    let started = std::time::Instant::now();
    let (ok, o) = b.save(&lines.join("\n"));
    assert!(ok, "{}", &o[..o.len().min(500)]);
    assert!(started.elapsed().as_secs() < 20, "{:?}", started.elapsed());
    has(&b.xml(), &[&format!("<f>A3+1</f><v>{}</v>", N + 3)]);
}

#[test]
fn far_cells_do_not_blow_up_and_survive() {
    let rows = format!(r#"{}<row r="100000"><c r="H100000" s="1"/></row>"#, num(1, "1"));
    let b = Book::new("far", &rows, "");
    assert!(b.table().len() < 100);
    b.edit("| 1 ", "| 2 ");
    has(&b.xml(), &[r#"<c r="H100000" s="1"/>"#, "<v>2</v>"]);
    let b = Book::new("toobig", r#"<row r="1048576"><c r="XFD1048576"><v>1</v></c></row>"#, "");
    let (ok, o) = run(&["open", &b.0]);
    assert!(!ok && o.contains("too large"), "{o}");
}

#[test]
fn sheet_names_are_validated() {
    let (b, _) = fresh("names", "| 1 |");
    for bad in ["sheet1", "a/b", "[x]", "", "  ", "'x", &"n".repeat(32)] {
        assert!(!run(&["addsheet", &b.0, bad]).0, "{bad:?}");
    }
    assert!(run(&["rensheet", &b.0, "Sheet1", "SHEET1"]).0);
}

#[test]
fn rename_and_delete_keep_workbook_consistent() {
    let (b, _) = fresh("sheets", "| 1 |");
    assert!(run(&["addsheet", &b.0, "B"]).0);
    assert!(run(&["addsheet", &b.0, "C"]).0);
    // thêm công thức + definedName trỏ sang B, tab đang chọn là C
    let mut parts = Vec::new();
    let mut z = zip::ZipArchive::new(std::fs::File::open(&b.0).unwrap()).unwrap();
    for i in 0..z.len() {
        let mut f = z.by_index(i).unwrap();
        let mut s = String::new();
        f.read_to_string(&mut s).unwrap();
        let name = f.name().to_string();
        if name == "xl/workbook.xml" {
            s = s.replace("<sheets>", r#"<bookViews><workbookView activeTab="2"/></bookViews><sheets>"#).replace(
                "</sheets>",
                r#"</sheets><definedNames><definedName name="x">B!$A$1</definedName><definedName name="y" localSheetId="2">C!$A$1</definedName></definedNames>"#,
            );
        }
        if name == "xl/worksheets/sheet1.xml" {
            s = s.replace("<v>1</v></c>", r#"<v>1</v></c><c r="B1"><f>B!A1+1</f><v>1</v></c>"#);
        }
        parts.push((name, s));
    }
    parts.push(("xl/worksheets/_rels/sheet2.xml.rels".into(), "<Relationships/>".into()));
    let mut w = zip::ZipWriter::new(std::fs::File::create(&b.0).unwrap());
    for (n, s) in parts {
        w.start_file(n, zip::write::FileOptions::default()).unwrap();
        w.write_all(s.as_bytes()).unwrap();
    }
    w.finish().unwrap();

    let (ok, o) = run(&["delsheet", &b.0, "B"]);
    assert!(!ok && o.contains("refer"), "{o}");
    assert!(run(&["rensheet", &b.0, "B", "Q 1's"]).0);
    has(&b.xml(), &["<f>&apos;Q 1&apos;&apos;s&apos;!A1+1</f>"]);
    has(&b.part("xl/workbook.xml"), &["Q 1&apos;&apos;s&apos;!$A$1"]);
    assert!(run(&["sheets", &b.0]).1.contains("Q 1's"));
    b.edit("| 1 | 1", "| 1 | 9");
    assert!(run(&["delsheet", &b.0, "Q 1's"]).0);
    let w = b.part("xl/workbook.xml");
    has(&w, &[r#"activeTab="1""#, r#"localSheetId="1""#]);
    assert!(!w.contains("Q 1"), "{w}");
    assert!(b.part("xl/worksheets/_rels/sheet2.xml.rels").is_empty());
}

#[test]
fn deleting_non_self_closing_sheet_works() {
    let (b, _) = fresh("paired", "| 1 |");
    assert!(run(&["addsheet", &b.0, "B"]).0);
    let mut z = zip::ZipArchive::new(std::fs::File::open(&b.0).unwrap()).unwrap();
    let mut parts = Vec::new();
    for i in 0..z.len() {
        let mut f = z.by_index(i).unwrap();
        let mut s = String::new();
        f.read_to_string(&mut s).unwrap();
        if f.name() == "xl/workbook.xml" {
            s = s.replace(r#"r:id="rId2"/>"#, r#"r:id="rId2"></sheet>"#);
        }
        parts.push((f.name().to_string(), s));
    }
    let mut w = zip::ZipWriter::new(std::fs::File::create(&b.0).unwrap());
    for (n, s) in parts {
        w.start_file(n, zip::write::FileOptions::default()).unwrap();
        w.write_all(s.as_bytes()).unwrap();
    }
    w.finish().unwrap();
    assert!(run(&["delsheet", &b.0, "B"]).0);
    assert_eq!(run(&["sheets", &b.0]).1.trim(), "Sheet1");
}

#[test]
fn quoted_color_phonetic_and_empty_font() {
    let (b, _) = fresh("color", "| 1 |");
    let (ok, o) = run(&["setbg", &b.0, "A1", "\"#FFE599\""]);
    assert!(ok, "{o}");
    let b = Book::new("rph", r#"<row r="1"><c r="A1" t="inlineStr"><is><t>漢</t><rPh sb="0" eb="1"><t>かん</t></rPh></is></c></row>"#, "");
    assert!(!b.table().contains('か'), "{}", b.table());
}

#[test]
fn row_shift_keeps_cached_value_of_unsupported_formula() {
    let rows = r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>VLOOKUP(A2,A2:A3,1)</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f>VLOOKUP(A3,A3:A3,1)</f><v>3</v></c></row>"#;
    let b = Book::new("shiftcache", rows, "");
    let t = b.table();
    let line = t.lines().find(|l| l.starts_with("| 2 ")).unwrap().to_string();
    let border = t.lines().next().unwrap();
    let new_row = line.replacen('2', "9", 1);
    let (ok, o) = b.save(&t.replacen(&line, &format!("{new_row}\n{border}\n{line}"), 1));
    assert!(ok, "{o}");
    // B1 không dời nhưng ref đổi -> ghi ref mới; B4 dời -> giữ cache.
    has(&b.xml(), &["<f>VLOOKUP(A3,A3:A4,1)</f><v>2</v>", "<f>VLOOKUP(A4,A4:A4,1)</f><v>3</v>"]);
}
