//! Đọc cấu trúc workbook từ file .xlsx (là 1 file ZIP chứa các XML con).
//!
//! Tương đương phần "đọc" của openpyxl.load_workbook(), nhưng viết tay bằng
//! quick-xml để tránh phụ thuộc 1 crate xlsx ngoài có API có thể thay đổi.

use std::collections::BTreeMap;
use std::io::Read;

use quick_xml::events::Event;
use quick_xml::reader::Reader;
use zip::ZipArchive;

use crate::coord::ref_to_col_row;
use crate::error::{AppError, AppResult};
use crate::model::{CellStyle, MergeRange, OrigCell, Rgb, SheetData, SheetEntry};

/// Đọc toàn bộ bytes của 1 entry trong zip theo path, trả lỗi rõ ràng nếu
/// không tồn tại (file .xlsx bị hỏng / không đúng cấu trúc OOXML).
pub fn read_zip_entry<R: Read + std::io::Seek>(
    archive: &mut ZipArchive<R>,
    path: &str,
) -> AppResult<Vec<u8>> {
    let mut file = archive
        .by_name(path)
        .map_err(|_| AppError(format!("Missing entry in xlsx: {path}")))?;
    let mut buf = Vec::new();
    file.read_to_end(&mut buf)?;
    Ok(buf)
}

/// Lấy giá trị 1 attribute trong tag XML hiện tại, nếu có.
fn get_attr(e: &quick_xml::events::BytesStart, key: &str) -> AppResult<Option<String>> {
    for attr in e.attributes() {
        let attr = attr?;
        if attr.key.as_ref() == key.as_bytes() {
            return Ok(Some(attr.unescape_value()?.into_owned()));
        }
    }
    Ok(None)
}

/// Đọc xl/sharedStrings.xml -> Vec<String> (index 0-based khớp với attribute
/// `t="s"` trong sheet XML, giống cách Excel/openpyxl dùng).
///
/// Mỗi `<si>` có thể chứa 1 `<t>` đơn giản, hoặc nhiều `<r><t>...</t></r>`
/// (rich text runs) -> ta nối toàn bộ text con lại, đủ dùng cho mục đích
/// hiển thị dạng bảng ASCII (không cần giữ định dạng rich text).
pub fn read_shared_strings(bytes: Option<&[u8]>) -> AppResult<Vec<String>> {
    let Some(bytes) = bytes else {
        return Ok(Vec::new());
    };
    let mut reader = Reader::from_reader(bytes);
    reader.trim_text(false);

    let mut strings = Vec::new();
    let mut current = String::new();
    let mut in_si = false;
    let mut in_t = false;
    let mut in_phonetic = false; // <rPh>: phiên âm, không thuộc giá trị ô
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) if e.local_name().as_ref() == b"si" => {
                in_si = true;
                current.clear();
            }
            Event::End(e) if e.local_name().as_ref() == b"si" => {
                in_si = false;
                strings.push(std::mem::take(&mut current));
            }
            Event::Start(e) if e.local_name().as_ref() == b"rPh" => in_phonetic = true,
            Event::End(e) if e.local_name().as_ref() == b"rPh" => in_phonetic = false,
            Event::Start(e) if in_si && !in_phonetic && e.local_name().as_ref() == b"t" => {
                in_t = true;
            }
            Event::End(e) if e.local_name().as_ref() == b"t" => {
                in_t = false;
            }
            Event::Text(t) if in_si && in_t => {
                current.push_str(&t.unescape()?);
            }
            // <si><t/></si> rỗng (self-closing) -> không có Text event, ok giữ "".
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    Ok(strings)
}

/// Đọc xl/styles.xml -> Vec<CellStyle>, đã resolve sẵn theo đúng INDEX của
/// `<cellXfs>` (chính là giá trị attribute `s="N"` trên mỗi `<c>` trong sheet
/// XML). Tương đương việc openpyxl tự resolve `cell.font` / `cell.fill` cho
/// từng cell, nhưng ở đây ta resolve 1 lần cho toàn bộ bảng cellXfs.
///
/// Cấu trúc styles.xml liên quan:
///   <fonts><font>...<b/><i/><color rgb="FFRRGGBB"/></font>...</fonts>
///   <fills><fill><patternFill patternType="solid"><fgColor rgb="FFRRGGBB"/></patternFill></fill>...</fills>
///   <cellXfs><xf fontId="N" fillId="M" .../>...</cellXfs>
/// `s="N"` trên <c> chính là index vào <cellXfs>, N trỏ tới fontId/fillId.
pub fn read_styles(bytes: Option<&[u8]>) -> AppResult<Vec<CellStyle>> {
    let Some(bytes) = bytes else {
        // Không có styles.xml -> coi như mọi cell dùng style mặc định (id 0).
        return Ok(vec![CellStyle::default()]);
    };

    // --- 1. Đọc <fonts> -> Vec<(bold, italic, color)> theo fontId ---
    #[derive(Default, Clone)]
    struct FontInfo {
        bold: bool,
        italic: bool,
        color: Option<Rgb>,
    }
    #[derive(Default, Clone)]
    struct FillInfo {
        bg: Option<Rgb>,
    }

    let mut fonts: Vec<FontInfo> = Vec::new();
    let mut fills: Vec<FillInfo> = Vec::new();
    let mut xfs: Vec<(u32, u32)> = Vec::new(); // (font_id, fill_id) theo cellXfs index

    let mut reader = Reader::from_reader(bytes);
    reader.trim_text(true);
    let mut buf = Vec::new();

    let mut in_fonts = false;
    let mut in_fills = false;
    let mut in_cell_xfs = false;
    let mut in_pattern_fill = false;
    let mut cur_font: Option<FontInfo> = None;
    let mut cur_fill: Option<FillInfo> = None;

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) if e.local_name().as_ref() == b"fonts" => in_fonts = true,
            Event::End(e) if e.local_name().as_ref() == b"fonts" => in_fonts = false,
            Event::Start(e) if e.local_name().as_ref() == b"fills" => in_fills = true,
            Event::End(e) if e.local_name().as_ref() == b"fills" => in_fills = false,
            Event::Start(e) if e.local_name().as_ref() == b"cellXfs" => in_cell_xfs = true,
            Event::End(e) if e.local_name().as_ref() == b"cellXfs" => in_cell_xfs = false,

            Event::Start(e) if in_fonts && e.local_name().as_ref() == b"font" => {
                cur_font = Some(FontInfo::default());
            }
            Event::Empty(e) if in_fonts && e.local_name().as_ref() == b"font" => fonts.push(FontInfo::default()),
            Event::End(e) if in_fonts && e.local_name().as_ref() == b"font" => {
                fonts.push(cur_font.take().unwrap_or_default());
            }
            Event::Start(e) | Event::Empty(e) if cur_font.is_some() && e.local_name().as_ref() == b"b" => {
                // <b/> hoặc <b val="1"/>; chỉ val="0" mới là false
                let is_false = get_attr(&e, "val")?.map(|v| v == "0").unwrap_or(false);
                if let Some(f) = cur_font.as_mut() {
                    f.bold = !is_false;
                }
            }
            Event::Start(e) | Event::Empty(e) if cur_font.is_some() && e.local_name().as_ref() == b"i" => {
                let is_false = get_attr(&e, "val")?.map(|v| v == "0").unwrap_or(false);
                if let Some(f) = cur_font.as_mut() {
                    f.italic = !is_false;
                }
            }
            Event::Start(e) | Event::Empty(e) if cur_font.is_some() && e.local_name().as_ref() == b"color" => {
                if let Some(rgb_attr) = get_attr(&e, "rgb")? {
                    if let Some(f) = cur_font.as_mut() {
                        f.color = Rgb::from_hex(&rgb_attr);
                    }
                }
                // color theme="N" (màu theo theme) — bỏ qua, coi như màu mặc định,
                // vì ta không parse theme1.xml (đủ dùng cho mục đích hiển thị ASCII).
            }

            Event::Start(e) if in_fills && e.local_name().as_ref() == b"fill" => {
                cur_fill = Some(FillInfo::default());
            }
            Event::Empty(e) if in_fills && e.local_name().as_ref() == b"fill" => fills.push(FillInfo::default()),
            Event::End(e) if in_fills && e.local_name().as_ref() == b"fill" => {
                fills.push(cur_fill.take().unwrap_or_default());
            }
            Event::Start(e) | Event::Empty(e)
                if cur_fill.is_some() && e.local_name().as_ref() == b"patternFill" =>
            {
                let pattern_type = get_attr(&e, "patternType")?;
                in_pattern_fill = pattern_type.as_deref() == Some("solid");
            }
            Event::Start(e) | Event::Empty(e)
                if in_pattern_fill && cur_fill.is_some() && e.local_name().as_ref() == b"fgColor" =>
            {
                if let Some(rgb_attr) = get_attr(&e, "rgb")? {
                    if let Some(fl) = cur_fill.as_mut() {
                        fl.bg = Rgb::from_hex(&rgb_attr);
                    }
                }
            }

            Event::Start(e) | Event::Empty(e) if in_cell_xfs && e.local_name().as_ref() == b"xf" => {
                let font_id: u32 = get_attr(&e, "fontId")?.and_then(|s| s.parse().ok()).unwrap_or(0);
                let fill_id: u32 = get_attr(&e, "fillId")?.and_then(|s| s.parse().ok()).unwrap_or(0);
                xfs.push((font_id, fill_id));
            }

            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    if xfs.is_empty() {
        return Ok(vec![CellStyle::default()]);
    }

    let styles = xfs
        .into_iter()
        .enumerate()
        .map(|(base, (font_id, fill_id))| {
            let font = fonts.get(font_id as usize).cloned().unwrap_or_default();
            let fill = fills.get(fill_id as usize).cloned().unwrap_or_default();
            CellStyle {
                bold: font.bold,
                italic: font.italic,
                font_color: font.color,
                bg_color: fill.bg,
                base: base as u32,
            }
        })
        .collect();

    Ok(styles)
}


/// theo đúng thứ tự hiển thị trong Excel (thứ tự tag <sheet> trong workbook.xml,
/// KHÔNG phải thứ tự file sheetN.xml vật lý trong zip).
pub fn read_sheet_entries(
    workbook_xml: &[u8],
    workbook_rels_xml: &[u8],
) -> AppResult<Vec<SheetEntry>> {
    // 1. Đọc rels: rId -> target path (relative tới xl/)
    let mut rels: BTreeMap<String, String> = BTreeMap::new();
    {
        let mut reader = Reader::from_reader(workbook_rels_xml);
        reader.trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf)? {
                Event::Empty(e) | Event::Start(e) if e.local_name().as_ref() == b"Relationship" => {
                    let id = get_attr(&e, "Id")?;
                    let target = get_attr(&e, "Target")?;
                    if let (Some(id), Some(target)) = (id, target) {
                        // Target thường dạng "worksheets/sheet1.xml" (relative tới xl/)
                        let full = if target.starts_with("/xl/") {
                            target.trim_start_matches('/').to_string()
                        } else if target.starts_with("xl/") {
                            target
                        } else {
                            format!("xl/{target}")
                        };
                        rels.insert(id, full);
                    }
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    // 2. Đọc workbook.xml: thứ tự + tên + r:id + sheetId của từng <sheet>
    let mut entries = Vec::new();
    {
        let mut reader = Reader::from_reader(workbook_xml);
        reader.trim_text(true);
        let mut buf = Vec::new();
        loop {
            match reader.read_event_into(&mut buf)? {
                Event::Empty(e) | Event::Start(e) if e.local_name().as_ref() == b"sheet" => {
                    let name = get_attr(&e, "name")?.unwrap_or_default();
                    let sheet_id: u32 = get_attr(&e, "sheetId")?
                        .and_then(|s| s.parse().ok())
                        .unwrap_or(0);
                    // r:id có namespace prefix "r:" -> tìm theo suffix vì
                    // quick-xml trả raw key kèm prefix khi không resolve namespace.
                    let mut rid = None;
                    for attr in e.attributes() {
                        let attr = attr?;
                        let key = attr.key.as_ref();
                        if key == b"r:id" || key.ends_with(b":id") {
                            rid = Some(attr.unescape_value()?.into_owned());
                        }
                    }
                    let rid = rid.ok_or_else(|| {
                        AppError(format!("Sheet '{name}' missing r:id in workbook.xml"))
                    })?;
                    let path = rels.get(&rid).cloned().ok_or_else(|| {
                        AppError(format!("Sheet '{name}' r:id={rid} not found in rels"))
                    })?;
                    entries.push(SheetEntry {
                        name,
                        path,
                        rid,
                        sheet_id,
                    });
                }
                Event::Eof => break,
                _ => {}
            }
            buf.clear();
        }
    }

    if entries.is_empty() {
        return Err(AppError("No sheets found in workbook.xml".to_string()));
    }

    Ok(entries)
}

/// Parse 1 file xl/worksheets/sheetN.xml -> SheetData (giá trị cell đã resolve
/// qua sharedStrings, danh sách merge ranges, kích thước max_row/max_col).
///
/// Tương đương việc openpyxl trả về `ws` với `data_only=True` (lấy giá trị đã
/// tính sẵn trong file, không tính lại công thức).
pub fn parse_sheet_xml(xml: &[u8], shared_strings: &[String], styles: &[CellStyle]) -> AppResult<SheetData> {
    let mut reader = Reader::from_reader(xml);
    reader.trim_text(false);
    let mut buf = Vec::new();

    let mut sheet = SheetData::default();
    sheet.styles = styles.to_vec();
    sheet.source = xml.to_vec();
    let mut cell_start = 0usize;
    let (mut cur_row, mut next_col) = (0u32, 1u32);
    let mut cur_shared: Option<String> = None;
    let mut masters: BTreeMap<String, (u32, u32, String)> = BTreeMap::new();
    let mut dependents: Vec<(u32, u32, String)> = Vec::new();

    // Trạng thái đang đọc 1 <c> cell
    let mut cur_ref: Option<String> = None;
    let mut cur_type: Option<String> = None; // attribute t="s"/"str"/"b"/"inlineStr"/...
    let mut cur_style_id: Option<u32> = None; // attribute s="N"
    let mut cur_value = String::new();
    let mut in_v = false;
    let mut in_is_t = false; // trong <is><t>...</t></is> (inline string)
    let mut in_phonetic = false;
    let mut in_c = false;
    // Trạng thái đọc thẻ <f> (formula) bên trong <c>. Chỉ những cell có
    // <f> KHÔNG phải shared/array (t="normal" hoặc không có attribute t)
    // mới được lưu vào sheet.formulas — xem cmd_open trong main.rs để biết
    // lý do (shared formula tham chiếu tới 1 master formula ở chỗ khác,
    // chưa hỗ trợ dịch offset cell reference ở đây).
    let mut cur_formula = String::new();
    let mut cur_formula_type: Option<String> = None;
    let mut in_f = false;

    loop {
        let before = reader.buffer_position();
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref e) | Event::Empty(ref e) if e.local_name().as_ref() == b"row" => {
                cur_row = get_attr(e, "r")?.and_then(|v| v.parse().ok()).unwrap_or(cur_row + 1);
                next_col = 1;
                let mut attrs = String::new();
                for a in e.attributes() {
                    let a = a?;
                    if a.key.as_ref() != b"r" && a.key.as_ref() != b"spans" {
                        attrs.push_str(&format!(
                            " {}=\"{}\"",
                            String::from_utf8_lossy(a.key.as_ref()),
                            String::from_utf8_lossy(&a.value)
                        ));
                    }
                }
                if !attrs.is_empty() {
                    sheet.row_attrs.insert(cur_row, attrs);
                }
            }
            ref ev @ (Event::Start(ref e) | Event::Empty(ref e)) if e.local_name().as_ref() == b"c" => {
                cell_start = before;
                cur_ref = Some(match get_attr(e, "r")? {
                    Some(r) => r,
                    None => crate::coord::col_row_to_ref(next_col, cur_row.max(1)),
                });
                cur_type = get_attr(e, "t")?;
                cur_style_id = get_attr(e, "s")?.and_then(|s| s.parse().ok());
                cur_value.clear();
                cur_formula.clear();
                cur_formula_type = None;
                cur_shared = None;
                if matches!(ev, Event::Start(_)) {
                    in_c = true;
                } else if let Some(r) = cur_ref.take() {
                    // <c r="A1"/> rỗng
                    let (col, row) = ref_to_col_row(&r)?;
                    next_col = col + 1;
                    let style = cur_style_id.unwrap_or(0);
                    if style != 0 {
                        sheet.cell_style_id.insert((row, col), style);
                    }
                    let raw = raw_cell(&xml[cell_start..reader.buffer_position()], &r);
                    sheet.orig.insert((row, col), OrigCell { style, raw, ..Default::default() });
                }
            }
            Event::End(e) if e.local_name().as_ref() == b"c" => {
                in_c = false;
                if let Some(cell_ref) = cur_ref.take() {
                    let (col, row) = ref_to_col_row(&cell_ref)?;
                    next_col = col + 1;
                    let style = cur_style_id.unwrap_or(0);
                    if style != 0 {
                        sheet.cell_style_id.insert((row, col), style);
                    }
                    let kind = cur_formula_type.as_deref().unwrap_or("normal");
                    if kind == "normal" && !cur_formula.is_empty() {
                        sheet.formulas.insert((row, col), cur_formula.clone());
                    } else if kind == "shared" {
                        if let Some(si) = &cur_shared {
                            if cur_formula.is_empty() {
                                dependents.push((row, col, si.clone()));
                            } else {
                                masters.insert(si.clone(), (row, col, cur_formula.clone()));
                                sheet.formulas.insert((row, col), cur_formula.clone());
                            }
                        }
                    }
                    let resolved = resolve_value(&cur_type, &cur_value, shared_strings);
                    sheet.orig.insert((row, col), OrigCell {
                        value: resolved.clone(),
                        formula: None, // điền sau khi giải shared formula
                        style,
                        kind: cur_type.take(),
                        shared: cur_shared.take(),
                        raw: raw_cell(&xml[cell_start..reader.buffer_position()], &cell_ref),
                    });
                    if !resolved.is_empty() {
                        sheet.set(row, col, resolved);
                    }
                }
                cur_type = None;
                cur_style_id = None;
                cur_value.clear();
                cur_formula.clear();
                cur_formula_type = None;
            }
            Event::Start(e) if in_c && e.local_name().as_ref() == b"v" => {
                in_v = true;
            }
            Event::End(e) if e.local_name().as_ref() == b"v" => {
                in_v = false;
            }
            Event::Start(e) if in_c && e.local_name().as_ref() == b"f" => {
                in_f = true;
                cur_formula.clear();
                cur_formula_type = get_attr(&e, "t")?; // None = "normal"
                cur_shared = get_attr(&e, "si")?;
            }
            Event::Empty(e) if in_c && e.local_name().as_ref() == b"f" => {
                // <f t="shared" si="3"/>: ô phụ thuộc, giải sau từ ô master.
                cur_formula_type = get_attr(&e, "t")?;
                cur_shared = get_attr(&e, "si")?;
            }
            Event::End(e) if e.local_name().as_ref() == b"f" => {
                in_f = false;
            }
            Event::Start(e) if in_c && e.local_name().as_ref() == b"is" => {
                // inline string container <is><t>...</t></is>
                let _ = e;
            }
            Event::Start(e) if e.local_name().as_ref() == b"rPh" => in_phonetic = true,
            Event::End(e) if e.local_name().as_ref() == b"rPh" => in_phonetic = false,
            Event::Start(e) if in_c && !in_phonetic && e.local_name().as_ref() == b"t" => {
                in_is_t = true;
            }
            Event::End(e) if e.local_name().as_ref() == b"t" => {
                in_is_t = false;
            }
            Event::Text(t) if in_v || in_is_t => {
                cur_value.push_str(&t.unescape()?);
            }
            Event::Text(t) if in_f => {
                cur_formula.push_str(&t.unescape()?);
            }
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == b"mergeCell" => {
                if let Some(range) = get_attr(&e, "ref")? {
                    let (min_col, min_row, max_col, max_row) = crate::coord::parse_range(&range)?;
                    sheet.merges.push(MergeRange {
                        min_row,
                        max_row,
                        min_col,
                        max_col,
                    });
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    for (row, col, si) in dependents {
        if let Some((r0, c0, text)) = masters.get(&si) {
            let f = crate::formula::shift_formula_refs(
                text,
                row as i64 - *r0 as i64,
                col as i64 - *c0 as i64,
            );
            sheet.formulas.insert((row, col), f);
        }
    }
    for (key, f) in &sheet.formulas {
        if let Some(o) = sheet.orig.get_mut(key) {
            o.formula = Some(f.clone());
        }
    }

    // Vùng hiển thị theo dữ liệu thật (không tin <dimension>). Ô trống chỉ có
    // định dạng được tính khi nằm gần dữ liệu; ở rất xa vẫn giữ nguyên khi lưu.
    let data: Vec<(u32, u32)> = sheet.cells.keys().chain(sheet.formulas.keys()).copied().collect();
    for (r, c) in data {
        sheet.max_row = sheet.max_row.max(r);
        sheet.max_col = sheet.max_col.max(c);
    }
    sheet.recompute_bounds();
    let (near_row, near_col) = (sheet.max_row + 1000, sheet.max_col + 100);
    let near: Vec<(u32, u32)> = sheet.orig.keys().filter(|k| k.0 <= near_row && k.1 <= near_col).copied().collect();
    for (r, c) in near {
        sheet.max_row = sheet.max_row.max(r);
        sheet.max_col = sheet.max_col.max(c);
    }
    // ponytail: bảng ASCII dựng toàn bộ vùng; quá lớn thì báo lỗi thay vì treo.
    let area = sheet.max_row as u64 * sheet.max_col as u64;
    if area > 3_000_000 {
        return Err(AppError(format!(
            "Sheet too large to show as a table: A1:{}",
            crate::coord::col_row_to_ref(sheet.max_col, sheet.max_row)
        )));
    }
    Ok(sheet)
}

/// Bytes gốc của 1 <c>, bảo đảm có attribute r (để chèn lại đúng chỗ).
fn raw_cell(bytes: &[u8], cell_ref: &str) -> String {
    let mut s = String::from_utf8_lossy(bytes).trim_start().to_string();
    let head = s.find('>').unwrap_or(0);
    if !s[..head].contains(" r=\"") {
        if let Some(at) = s.find([' ', '/', '>']) {
            s.insert_str(at, &format!(" r=\"{cell_ref}\""));
        }
    }
    s
}

/// Resolve giá trị thô (<v> text) theo type attribute, giống cách Excel diễn
/// giải nội dung cell:
///   t="s"        -> index vào sharedStrings
///   t="str"      -> kết quả công thức dạng chuỗi, dùng trực tiếp
///   t="inlineStr"-> đã resolve sẵn trong cur_value qua <is><t>
///   t="b"        -> boolean "1"/"0" -> "TRUE"/"FALSE" (giống openpyxl)
///   None / "n"   -> số, dùng trực tiếp (giữ nguyên text số trong XML)
fn resolve_value(cell_type: &Option<String>, raw: &str, shared: &[String]) -> String {
    match cell_type.as_deref() {
        Some("s") => raw
            .parse::<usize>()
            .ok()
            .and_then(|i| shared.get(i))
            .cloned()
            .unwrap_or_default(),
        Some("b") => {
            if raw == "1" {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }
        }
        _ => raw.to_string(),
    }
}
