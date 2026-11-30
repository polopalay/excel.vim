//! Ghi lại file .xlsx sau khi sửa nội dung 1 sheet.
//!
//! Chiến lược: copy y nguyên TOÀN BỘ entry trong zip gốc, CHỈ thay thế nội
//! dung file XML của đúng sheet đang sửa. Điều này đảm bảo không làm hỏng
//! style, theme, ảnh, sheet khác, v.v. — tương tự việc Python chỉ
//! `ws.cell(...).value = ...` rồi `wb.save()` (openpyxl tự giữ các phần khác),
//! nhưng ở đây ta làm thủ công ở mức zip entry.
//!
//! Giá trị cell luôn được ghi dưới dạng `t="inlineStr"` (`<is><t>...</t></is>`)
//! thay vì dùng sharedStrings. Lý do: inline string không cần đồng bộ index
//! với xl/sharedStrings.xml (nguồn lỗi phổ biến nếu tính sai), Excel đọc loại
//! này hoàn toàn bình thường, chỉ đổi nhẹ cách lưu trữ nội bộ.

use std::collections::{BTreeMap, BTreeSet};
use std::io::{Read, Seek, Write};

use quick_xml::events::{BytesStart, Event};
use quick_xml::writer::Writer;
use zip::write::FileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::coord::{col_row_to_ref, ref_to_col_row};
use crate::error::{AppError, AppResult};
use crate::model::{CellStyle, SheetData};

/// Escape ký tự đặc biệt XML trong text node. quick-xml's BytesText::new
/// không tự escape, nên ta escape thủ công trước khi đưa vào BytesText.
fn xml_escape_text(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            // Excel chấp nhận literal newline trong <t xml:space="preserve">,
            // không cần escape \n / \r ở mức XML text.
            // Ký tự điều khiển khác làm XML không hợp lệ.
            '\t' | '\n' | '\r' => out.push(ch),
            c if (c as u32) < 0x20 || c == '\u{FFFE}' || c == '\u{FFFF}' => {}
            _ => out.push(ch),
        }
    }
    out
}

/// Xác định attribute t="..." và text ghi vào <v> cho 1 cell CÓ công thức,
/// dựa trên giá trị HIỂN THỊ (đã cache) của nó: số / bool / lỗi chuẩn Excel,
/// còn lại (kể cả rỗng, "nan", #CIRCULAR!) là chuỗi.
fn formula_cached_type_and_value(value: &str) -> (Option<&'static str>, String) {
    const ERRORS: &[&str] = &["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"];
    let number = value.bytes().all(|b| b.is_ascii_digit() || b"+-.eE".contains(&b))
        && value.parse::<f64>().is_ok_and(f64::is_finite);
    if number {
        (None, value.to_string())
    } else if value == "TRUE" {
        (Some("b"), "1".to_string())
    } else if value == "FALSE" {
        (Some("b"), "0".to_string())
    } else if ERRORS.contains(&value) {
        (Some("e"), value.to_string())
    } else {
        (Some("str"), value.to_string())
    }
}

/// Hàm Excel 2016+ phải ghi kèm tiền tố _xlfn. trong file.
fn with_xlfn(formula: &str) -> String {
    let mut out = String::with_capacity(formula.len());
    let mut in_string = false;
    for (i, c) in formula.char_indices() {
        in_string ^= c == '"';
        let word_before = out.chars().last().is_some_and(|p| p.is_alphanumeric() || p == '_' || p == '.');
        if !in_string && !word_before && formula[i..].get(..7).is_some_and(|w| w.eq_ignore_ascii_case("CONCAT(")) {
            out.push_str("_xlfn.");
        }
        out.push(c);
    }
    out
}

const SKELETON: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dimension ref=\"A1\"/><sheetData/></worksheet>";

/// Các element đứng SAU <mergeCells> theo schema CT_Worksheet.
const AFTER_MERGES: &[&str] = &[
    "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
    "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
    "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
];

/// Element con trực tiếp của root: (tên local, start, end).
fn top_level(xml: &str) -> Vec<(String, usize, usize)> {
    let mut reader = quick_xml::reader::Reader::from_str(xml);
    let mut out = Vec::new();
    let mut depth = 0usize;
    let mut open = (String::new(), 0usize);
    loop {
        let before = reader.buffer_position();
        match reader.read_event() {
            Ok(Event::Start(e)) => {
                if depth == 1 {
                    open = (String::from_utf8_lossy(e.local_name().as_ref()).into_owned(), before);
                }
                depth += 1;
            }
            Ok(Event::Empty(e)) if depth == 1 => out.push((
                String::from_utf8_lossy(e.local_name().as_ref()).into_owned(),
                before,
                reader.buffer_position(),
            )),
            Ok(Event::End(_)) => {
                depth = depth.saturating_sub(1);
                if depth == 1 {
                    out.push((open.0.clone(), open.1, reader.buffer_position()));
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
    }
    out
}

pub fn looks_numeric(s: &str) -> bool {
    // "007", SĐT, mã dài >15 chữ số -> giữ là chữ.
    let t = s.strip_prefix('-').unwrap_or(s);
    t.starts_with(|c: char| c.is_ascii_digit())
        && !(t.len() > 1 && t.starts_with('0') && !t[1..].starts_with('.'))
        && t.chars().filter(char::is_ascii_digit).count() <= 15
        && t.chars().all(|c| c.is_ascii_digit() || "+-.eE".contains(c))
        && s.parse::<f64>().is_ok_and(f64::is_finite)
}

fn cell_unchanged(sheet: &SheetData, key: (u32, u32)) -> bool {
    sheet.orig.get(&key).is_some_and(|o| {
        o.value == sheet.get(key.0, key.1).unwrap_or("")
            && o.formula.as_ref() == sheet.formulas.get(&key)
            && o.style == sheet.cell_style_id.get(&key).copied().unwrap_or(0)
            && (!sheet.forced_text.contains(&key) || matches!(o.kind.as_deref(), Some("s" | "str" | "inlineStr")))
    })
}

/// Ref đang ghi trong raw XML của cell.
fn raw_ref(raw: &str) -> &str {
    raw.split_once(" r=\"").and_then(|(_, r)| r.split_once('"')).map(|(r, _)| r).unwrap_or("")
}

/// Sinh sheet XML: giữ nguyên XML gốc (cols, sheetViews, conditional format,
/// hyperlinks...), chỉ thay dimension, sheetData, mergeCells. Cell không đổi
/// ghi lại nguyên byte.
pub fn render_sheet_xml(sheet: &SheetData) -> AppResult<Vec<u8>> {
    let source = if sheet.source.is_empty() {
        SKELETON.to_string()
    } else {
        String::from_utf8(sheet.source.clone())?
    };
    let parts = top_level(&source);
    // Prefix namespace ("x:") nếu file dùng.
    let p = parts
        .iter()
        .find(|k| k.0 == "sheetData")
        .and_then(|k| source[k.1 + 1..k.2].split_once("sheetData"))
        .map(|(p, _)| p.to_string())
        .ok_or_else(|| AppError("sheetData not found in sheet XML".to_string()))?;

    let keys: BTreeSet<(u32, u32)> = sheet
        .cells
        .keys()
        .chain(sheet.cell_style_id.keys())
        .chain(sheet.orig.keys())
        .chain(sheet.formulas.keys())
        .copied()
        .collect();
    let in_place = |key: (u32, u32)| {
        cell_unchanged(sheet, key) && raw_ref(&sheet.orig[&key].raw) == col_row_to_ref(key.1, key.0)
    };
    // Shared formula: 1 thành viên đổi/dời -> cả nhóm ghi lại thành công thức thường.
    let present: BTreeSet<&str> = sheet
        .orig
        .iter()
        .filter(|(k, _)| in_place(**k))
        .filter_map(|(_, o)| o.shared.as_deref())
        .collect();
    let mut broken: BTreeSet<&str> = sheet
        .orig
        .iter()
        .filter(|(k, _)| !in_place(**k))
        .filter_map(|(_, o)| o.shared.as_deref())
        .collect();
    // Master bị xoá hẳn thì không còn trong orig.
    for si in &present {
        let has_master = sheet
            .orig
            .values()
            .any(|o| o.shared.as_deref() == Some(*si) && o.raw.contains(" ref=\""));
        if !has_master {
            broken.insert(si);
        }
    }

    // Array/data table formula không được theo dõi: ô trong vùng của nó mà bị
    // dời thì <f ref=...> sẽ sai -> từ chối thay vì âm thầm mất công thức.
    let arrays: Vec<(u32, u32, u32, u32)> = sheet.orig.values().filter_map(|o| array_range(&o.raw)).collect();
    if !arrays.is_empty() {
        for (&(row, col), o) in &sheet.orig {
            let Ok((c, r)) = ref_to_col_row(raw_ref(&o.raw)) else { continue };
            if (r, c) != (row, col)
                && arrays.iter().any(|a| (a.0..=a.2).contains(&c) && (a.1..=a.3).contains(&r))
            {
                return Err(AppError(format!(
                    "NOT saved: array formula at {} would move (not supported)",
                    raw_ref(&o.raw)
                )));
            }
        }
    }

    let mut max = (sheet.max_row.max(1), sheet.max_col.max(1));
    let mut rows: BTreeMap<u32, String> = sheet.row_attrs.keys().map(|&r| (r, String::new())).collect();
    for key @ (row, col) in keys {
        let cell_ref = col_row_to_ref(col, row);
        let orig = sheet.orig.get(&key);
        let xml = match orig {
            Some(o) if cell_unchanged(sheet, key) && !o.shared.as_deref().is_some_and(|s| broken.contains(s)) => {
                if raw_ref(&o.raw) == cell_ref {
                    o.raw.clone()
                } else if o.formula.is_none() && !o.raw.contains("f>") {
                    o.raw.replacen(&format!(" r=\"{}\"", raw_ref(&o.raw)), &format!(" r=\"{cell_ref}\""), 1)
                } else {
                    new_cell(sheet, key, &cell_ref, &p)
                }
            }
            // Chỉ đổi style ô array formula: giữ nguyên công thức.
            Some(o) if array_range(&o.raw).is_some() && o.value == sheet.get(row, col).unwrap_or("") && !sheet.formulas.contains_key(&key) => {
                let mut raw = o.raw.clone();
                set_attr(&mut raw, "s", &sheet.cell_style_id.get(&key).copied().unwrap_or(0).to_string());
                raw
            }
            _ => new_cell(sheet, key, &cell_ref, &p),
        };
        if !xml.is_empty() {
            max = (max.0.max(row), max.1.max(col));
            rows.entry(row).or_default().push_str(&xml);
        }
    }

    let mut data = format!("<{p}sheetData>");
    for (row, cells) in rows {
        let attrs = sheet.row_attrs.get(&row).map(String::as_str).unwrap_or("");
        data.push_str(&format!("<{p}row r=\"{row}\"{attrs}>{cells}</{p}row>"));
    }
    data.push_str(&format!("</{p}sheetData>"));

    let mut merges = String::new();
    if !sheet.merges.is_empty() {
        merges = format!("<{p}mergeCells count=\"{}\">", sheet.merges.len());
        for m in &sheet.merges {
            merges.push_str(&format!(
                "<{p}mergeCell ref=\"{}:{}\"/>",
                col_row_to_ref(m.min_col, m.min_row),
                col_row_to_ref(m.max_col, m.max_row)
            ));
        }
        merges.push_str(&format!("</{p}mergeCells>"));
    }
    let dim = format!(
        "<{p}dimension ref=\"A1:{}\"/>",
        col_row_to_ref(max.1, max.0)
    );

    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let has_merges = parts.iter().any(|k| k.0 == "mergeCells");
    for (name, a, b) in &parts {
        match name.as_str() {
            "dimension" => edits.push((*a, *b, dim.clone())),
            "sheetData" => edits.push((*a, *b, data.clone())),
            "mergeCells" => edits.push((*a, *b, merges.clone())),
            _ => {}
        }
    }
    if !has_merges && !merges.is_empty() {
        let at = parts
            .iter()
            .find(|k| AFTER_MERGES.contains(&k.0.as_str()))
            .map(|k| k.1)
            .unwrap_or_else(|| source.rfind("</").unwrap_or(source.len()));
        edits.push((at, at, merges));
    }
    edits.sort_by_key(|e| (e.0, e.1));
    let mut out = source;
    for (a, b, x) in edits.into_iter().rev() {
        out.replace_range(a..b, &x);
    }
    Ok(out.into_bytes())
}

/// (min_col, min_row, max_col, max_row) nếu ô là chủ array/data table formula.
fn array_range(raw: &str) -> Option<(u32, u32, u32, u32)> {
    if !raw.contains(" t=\"array\"") && !raw.contains(" t=\"dataTable\"") {
        return None;
    }
    let f = &raw[raw.find("f ")?..];
    crate::coord::parse_range(&attr_of(&f[..f.find('>')?], "ref")?).ok()
}

/// Ghi mới 1 cell: số là <v> số, TRUE/FALSE là boolean, còn lại inline string.
fn new_cell(sheet: &SheetData, key: (u32, u32), cell_ref: &str, p: &str) -> String {
    let style = sheet.cell_style_id.get(&key).copied().unwrap_or(0);
    let s = if style != 0 { format!(" s=\"{style}\"") } else { String::new() };
    let value = sheet.get(key.0, key.1).unwrap_or("");
    if let Some(f) = sheet.formulas.get(&key) {
        let (t, v) = formula_cached_type_and_value(value);
        let t = t.map(|t| format!(" t=\"{t}\"")).unwrap_or_default();
        return format!(
            "<{p}c r=\"{cell_ref}\"{s}{t}><{p}f>{}</{p}f><{p}v>{}</{p}v></{p}c>",
            xml_escape_text(&with_xlfn(f)),
            xml_escape_text(&v)
        );
    }
    if value.is_empty() {
        return if style != 0 { format!("<{p}c r=\"{cell_ref}\"{s}/>") } else { String::new() };
    }
    // Cell vốn là chữ dạng số ("10" nhập kiểu text) giữ nguyên kiểu chữ.
    let was_text_number = sheet.orig.get(&key).is_some_and(|o| {
        matches!(o.kind.as_deref(), Some("s") | Some("str")) && looks_numeric(&o.value)
    });
    // Nội dung không đổi (chỉ đổi style) thì giữ kiểu cũ.
    let same_text = sheet.orig.get(&key).is_some_and(|o| {
        o.value == value && matches!(o.kind.as_deref(), Some("s") | Some("str") | Some("inlineStr"))
    });
    let text = was_text_number || same_text || sheet.forced_text.contains(&key);
    if !text && looks_numeric(value) {
        format!("<{p}c r=\"{cell_ref}\"{s}><{p}v>{value}</{p}v></{p}c>")
    } else if !text && (value == "TRUE" || value == "FALSE") {
        format!("<{p}c r=\"{cell_ref}\"{s} t=\"b\"><{p}v>{}</{p}v></{p}c>", (value == "TRUE") as u8)
    } else {
        format!(
            "<{p}c r=\"{cell_ref}\"{s} t=\"inlineStr\"><{p}is><{p}t xml:space=\"preserve\">{}</{p}t></{p}is></{p}c>",
            xml_escape_text(value)
        )
    }
}

/// Ghi lại .xlsx: entry không đổi copy nguyên byte nén (nhanh), entry trong
/// `replacements` thay mới, entry trong `removals` bỏ đi.
pub fn write_xlsx_replacing_entries<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    replacements: &[(&str, Vec<u8>)],
    removals: &[&str],
) -> AppResult<Vec<u8>> {
    let mut out_buf = Vec::new();
    {
        let cursor = std::io::Cursor::new(&mut out_buf);
        let mut zw = ZipWriter::new(cursor);
        let options = FileOptions::default().compression_method(zip::CompressionMethod::Deflated);

        for i in 0..archive.len() {
            let entry = archive.by_index_raw(i)?;
            let name = entry.name().to_string();
            if removals.contains(&name.as_str()) || replacements.iter().any(|(p, _)| *p == name) {
                continue;
            }
            zw.raw_copy_file(entry)?;
        }
        for (path, bytes) in replacements {
            zw.start_file(*path, options)?;
            zw.write_all(bytes)?;
        }
        zw.finish()?;
    }
    Ok(out_buf)
}

/// Đồng bộ lại xl/styles.xml gốc để chứa đủ font/fill/cellXfs cho TOÀN BỘ
/// style trong `sheet.styles` (bao gồm style mới do user thêm qua lệnh
/// setbg, vốn không tồn tại trong file gốc). Style cũ (index < số cellXfs
/// gốc) được giữ NGUYÊN VẸN bytes-for-bytes — chỉ append thêm phần tử mới
/// vào cuối <fonts>/<fills>/<cellXfs>, nên không ảnh hưởng cell nào khác.
///
/// Trả về `None` nếu không có style mới nào cần thêm (tức styles.xml gốc đã
/// đủ dùng) — caller có thể bỏ qua, không cần ghi lại styles.xml.
pub fn sync_styles_xml(
    original_styles_xml: Option<&[u8]>,
    all_styles: &[CellStyle],
) -> AppResult<Option<Vec<u8>>> {
    // Số cellXfs gốc đã tồn tại trong file (= độ dài Vec<CellStyle> mà
    // read_styles() trả về khi đọc lần đầu). Nếu all_styles không có gì
    // mới hơn con số đó thì không cần sửa styles.xml.
    let existing_xml = match original_styles_xml {
        Some(b) => b.to_vec(),
        None => default_styles_xml(),
    };

    let existing_count = count_cell_xfs(&existing_xml)?;
    if all_styles.len() <= existing_count {
        return Ok(None);
    }

    let new_styles = &all_styles[existing_count..];

    let mut reader = quick_xml::reader::Reader::from_reader(existing_xml.as_slice());
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();

    let text = String::from_utf8_lossy(&existing_xml).into_owned();
    let fonts = section_children(&text, "fonts");
    let xfs = section_children(&text, "cellXfs");
    let existing_fill_count = count_tag(&existing_xml, b"fills", b"fill")?;
    let existing_font_count = fonts.len();

    let mut new_font_tags: Vec<String> = Vec::new();
    let mut new_fill_tags: Vec<String> = Vec::new();
    let mut new_xf_tags: Vec<String> = Vec::new();

    for style in new_styles {
        // Clone xf/font GỐC rồi chỉ đổi phần khác, giữ numFmt, viền, font...
        let base = all_styles.get(style.base as usize).cloned().unwrap_or_default();
        let base_xf = xfs
            .get(style.base as usize)
            .cloned()
            .unwrap_or_else(|| "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>".to_string());
        let mut xf = base_xf.clone();

        if (style.bold, style.italic, style.font_color) != (base.bold, base.italic, base.font_color) {
            let font_id: usize = attr_of(&base_xf, "fontId").and_then(|v| v.parse().ok()).unwrap_or(0);
            let mut font = fonts.get(font_id).cloned().unwrap_or_else(|| "<font/>".to_string());
            if font.ends_with("/>") && !font.contains("><") {
                font = format!("{}></font>", &font[..font.len() - 2]);
            }
            let mut add = String::new();
            for (tag, on, was) in [("b", style.bold, base.bold), ("i", style.italic, base.italic)] {
                if on != was {
                    remove_empty_tag(&mut font, tag);
                    if on {
                        add.push_str(&format!("<{tag}/>"));
                    }
                }
            }
            if style.font_color != base.font_color {
                remove_empty_tag(&mut font, "color");
                if let Some(c) = style.font_color {
                    add.push_str(&format!("<color rgb=\"FF{}\"/>", c.to_hex()));
                }
            }
            let at = font.find('>').map(|i| i + 1).unwrap_or(0);
            font.insert_str(at, &add);
            set_attr(&mut xf, "fontId", &(existing_font_count + new_font_tags.len()).to_string());
            set_attr(&mut xf, "applyFont", "1");
            new_font_tags.push(font);
        }

        if style.bg_color != base.bg_color {
            let fill_id = match style.bg_color {
                Some(bg) => {
                    new_fill_tags.push(format!(
                        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF{hex}\"/><bgColor rgb=\"FF{hex}\"/></patternFill></fill>",
                        hex = bg.to_hex()
                    ));
                    existing_fill_count + new_fill_tags.len() - 1
                }
                None => 0,
            };
            set_attr(&mut xf, "fillId", &fill_id.to_string());
            set_attr(&mut xf, "applyFill", "1");
        }
        new_xf_tags.push(xf);
    }

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Eof => break,
            Event::End(e) if e.local_name().as_ref() == b"fonts" => {
                for tag in &new_font_tags {
                    writer.get_mut().extend_from_slice(tag.as_bytes());
                }
                writer.write_event(Event::End(e))?;
            }
            Event::End(e) if e.local_name().as_ref() == b"fills" => {
                for tag in &new_fill_tags {
                    writer.get_mut().extend_from_slice(tag.as_bytes());
                }
                writer.write_event(Event::End(e))?;
            }
            Event::End(e) if e.local_name().as_ref() == b"cellXfs" => {
                for tag in &new_xf_tags {
                    writer.get_mut().extend_from_slice(tag.as_bytes());
                }
                writer.write_event(Event::End(e))?;
            }
            // Cập nhật lại count="N" trên <fonts>, <fills>, <cellXfs> để khớp
            // số lượng thực tế sau khi append (Excel không bắt buộc nhưng
            // 1 số phiên bản LibreOffice kiểm tra, nên cập nhật cho chuẩn).
            Event::Start(e) if e.local_name().as_ref() == b"fonts" => {
                writer.write_event(Event::Start(rewrite_count(&e, existing_font_count + new_font_tags.len())?))?;
            }
            Event::Start(e) if e.local_name().as_ref() == b"fills" => {
                writer.write_event(Event::Start(rewrite_count(&e, existing_fill_count + new_fill_tags.len())?))?;
            }
            Event::Start(e) if e.local_name().as_ref() == b"cellXfs" => {
                writer.write_event(Event::Start(rewrite_count(&e, existing_count + new_xf_tags.len())?))?;
            }
            other => {
                writer.write_event(other)?;
            }
        }
        buf.clear();
    }

    Ok(Some(writer.into_inner()))
}

/// XML của từng element con trong <name>...</name>.
fn section_children(xml: &str, name: &str) -> Vec<String> {
    top_level(xml)
        .into_iter()
        .find(|k| k.0 == name)
        .map(|(_, a, b)| {
            let section = &xml[a..b];
            top_level(section).into_iter().map(|(_, x, y)| section[x..y].to_string()).collect()
        })
        .unwrap_or_default()
}

fn attr_of(elem: &str, key: &str) -> Option<String> {
    let (_, rest) = elem.split_once(&format!(" {key}=\""))?;
    rest.split_once('"').map(|(v, _)| v.to_string())
}

/// Đặt attribute trên thẻ mở đầu tiên.
fn set_attr(elem: &mut String, key: &str, value: &str) {
    if let Some(old) = attr_of(elem, key) {
        *elem = elem.replacen(&format!(" {key}=\"{old}\""), &format!(" {key}=\"{value}\""), 1);
    } else if let Some(at) = elem.find([' ', '/', '>']) {
        elem.insert_str(at, &format!(" {key}=\"{value}\""));
    }
}

/// Xoá <tag .../> (self-closing) trong 1 <font>.
fn remove_empty_tag(font: &mut String, tag: &str) {
    for (name, a, b) in top_level(font).into_iter().rev() {
        if name == tag {
            font.replace_range(a..b, "");
        }
    }
}

/// Đếm số tag con trực tiếp (ví dụ <font> trong <fonts>) để biết id tiếp
/// theo sẽ append vào đâu.
fn count_tag(xml: &[u8], parent_local: &[u8], child_local: &[u8]) -> AppResult<usize> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(true);
    let mut buf = Vec::new();
    let mut in_parent = false;
    let mut depth = 0i32;
    let mut count = 0usize;
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) if e.local_name().as_ref() == parent_local => {
                in_parent = true;
                depth = 0;
            }
            Event::End(e) if e.local_name().as_ref() == parent_local => {
                in_parent = false;
            }
            Event::Start(e) if in_parent && e.local_name().as_ref() == child_local && depth == 0 => {
                count += 1;
                depth += 1;
            }
            Event::Start(_) if in_parent => depth += 1,
            Event::End(_) if in_parent && depth > 0 => depth -= 1,
            Event::Empty(e) if in_parent && e.local_name().as_ref() == child_local && depth == 0 => {
                count += 1;
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(count)
}

fn count_cell_xfs(xml: &[u8]) -> AppResult<usize> {
    count_tag(xml, b"cellXfs", b"xf")
}

/// Tạo lại 1 BytesStart với attribute count="N" được ghi đè (hoặc thêm mới
/// nếu chưa có), giữ nguyên mọi attribute khác.
fn rewrite_count<'a>(e: &BytesStart<'a>, new_count: usize) -> AppResult<BytesStart<'static>> {
    let mut new_tag = BytesStart::new(String::from_utf8(e.name().as_ref().to_vec())?);
    let mut had_count = false;
    for attr in e.attributes() {
        let attr = attr?;
        if attr.key.as_ref() == b"count" {
            let count_str = new_count.to_string();
            new_tag.push_attribute(("count", count_str.as_str()));
            had_count = true;
        } else {
            let key = String::from_utf8(attr.key.as_ref().to_vec())?;
            let val = attr.unescape_value()?.into_owned();
            new_tag.push_attribute((key.as_str(), val.as_str()));
        }
    }
    if !had_count {
        let count_str = new_count.to_string();
        new_tag.push_attribute(("count", count_str.as_str()));
    }
    Ok(new_tag)
}

/// styles.xml tối giản dùng khi file gốc KHÔNG có xl/styles.xml (trường hợp
/// hiếm, vì openpyxl luôn ghi styles.xml, nhưng vẫn cần fallback an toàn).
fn default_styles_xml() -> Vec<u8> {
    br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="1"><fill><patternFill patternType="none"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"#
        .to_vec()
}
