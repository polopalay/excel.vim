//! Quản lý sheet (list/create/rename/delete) — port từ
//! `list_sheets/create_sheet/rename_sheet/delete_sheet` trong excel.py,
//! thao tác trực tiếp trên xl/workbook.xml + xl/workbook.xml.rels +
//! [Content_Types].xml, copy mọi entry khác y nguyên.

use std::io::{Read, Seek};

use quick_xml::events::{BytesStart, BytesText, Event};
use quick_xml::writer::Writer;
use zip::ZipArchive;

use crate::bail;
use crate::error::AppResult;
use crate::model::SheetEntry;
use crate::xlsx_read::read_zip_entry;
use crate::xlsx_write::write_xlsx_replacing_entries;

pub fn list_sheet_names(entries: &[SheetEntry]) -> Vec<String> {
    entries.iter().map(|e| e.name.clone()).collect()
}

/// Tìm sheetId lớn nhất hiện có để sinh sheetId mới (giống cách Excel/openpyxl
/// đảm bảo sheetId không bao giờ trùng, kể cả sau khi xoá sheet khác).
fn next_sheet_id(entries: &[SheetEntry]) -> u32 {
    entries.iter().map(|e| e.sheet_id).max().unwrap_or(0) + 1
}

/// Tìm số thứ tự sheetN.xml tiếp theo còn trống trong xl/worksheets/, để file
/// mới không đè lên sheet đã tồn tại.
fn next_sheet_file_index<R: Read + Seek>(archive: &mut ZipArchive<R>) -> u32 {
    let mut max_n = 0u32;
    for i in 0..archive.len() {
        if let Ok(entry) = archive.by_index(i) {
            let name = entry.name();
            if let Some(rest) = name
                .strip_prefix("xl/worksheets/sheet")
                .and_then(|s| s.strip_suffix(".xml"))
            {
                if let Ok(n) = rest.parse::<u32>() {
                    max_n = max_n.max(n);
                }
            }
        }
    }
    max_n + 1
}

/// Quy tắc tên sheet của Excel; `own` = tên hiện tại khi đổi tên.
fn validate_name(entries: &[SheetEntry], name: &str, own: Option<&str>) -> AppResult<()> {
    if name.trim().is_empty() || name.chars().count() > 31 {
        bail!("Invalid sheet name (1-31 characters): {name:?}");
    }
    if name.contains([':', '\\', '/', '?', '*', '[', ']'])
        || name.starts_with('\'')
        || name.ends_with('\'')
        || name.chars().any(char::is_control)
    {
        bail!("Invalid sheet name (no : \\ / ? * [ ] and no ' at either end): {name:?}");
    }
    let lower = name.to_lowercase();
    if entries.iter().any(|e| Some(e.name.as_str()) != own && e.name.to_lowercase() == lower) {
        bail!("Sheet already exists: {name}");
    }
    Ok(())
}

/// xl/worksheets/sheet2.xml -> xl/worksheets/_rels/sheet2.xml.rels
fn rels_of(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

/// Tạo sheet mới: thêm 1 entry sheetN.xml rỗng + cập nhật workbook.xml,
/// workbook.xml.rels, [Content_Types].xml. Trả về bytes file .xlsx mới.
pub fn create_sheet<R: Read + Seek>(
    mut archive: ZipArchive<R>,
    entries: &[SheetEntry],
    new_name: &str,
    workbook_xml: &[u8],
    rels_xml: &[u8],
    content_types_xml: &[u8],
) -> AppResult<Vec<u8>> {
    validate_name(entries, new_name, None)?;

    let file_idx = next_sheet_file_index(&mut archive);
    let sheet_id = next_sheet_id(entries);
    let new_path = format!("xl/worksheets/sheet{file_idx}.xml");
    let new_rid = next_free_rid(rels_xml)?;

    let empty_sheet_xml = crate::xlsx_write::render_sheet_xml(&crate::save_logic::empty_sheet())?;

    let new_workbook_xml = add_sheet_to_workbook_xml(workbook_xml, new_name, &new_rid, sheet_id)?;
    let new_rels_xml = add_relationship_to_rels(rels_xml, &new_rid, &format!("worksheets/sheet{file_idx}.xml"))?;
    let new_content_types_xml =
        add_override_to_content_types(content_types_xml, &format!("/xl/worksheets/sheet{file_idx}.xml"))?;

    write_xlsx_replacing_entries(
        &mut archive,
        &[
            ("xl/workbook.xml", new_workbook_xml),
            ("xl/_rels/workbook.xml.rels", new_rels_xml),
            ("[Content_Types].xml", new_content_types_xml),
            (new_path.as_str(), empty_sheet_xml),
        ],
        // .rels mồ côi cùng tên (sheet đã xoá trước đây) không được thừa kế.
        &[rels_of(&new_path).as_str()],
    )
}

/// Các part có công thức tham chiếu sheet: worksheet + chart.
fn formula_parts<R: Read + Seek>(archive: &ZipArchive<R>) -> Vec<String> {
    archive
        .file_names()
        .filter(|n| {
            (n.starts_with("xl/worksheets/") || n.starts_with("xl/charts/"))
                && n.ends_with(".xml")
                && !n.contains("/_rels/")
        })
        .map(str::to_string)
        .collect()
}

/// Đổi tên sheet: workbook.xml + mọi công thức / definedName trỏ tới nó.
pub fn rename_sheet<R: Read + Seek>(
    mut archive: ZipArchive<R>,
    entries: &[SheetEntry],
    old_name: &str,
    new_name: &str,
    workbook_xml: &[u8],
) -> AppResult<Vec<u8>> {
    let target = entries
        .iter()
        .find(|e| e.name == old_name)
        .ok_or_else(|| crate::error::AppError(format!("Sheet not found: {old_name}")))?;
    validate_name(entries, new_name, Some(old_name))?;

    let renamed = edit_elements(workbook_xml, b"sheet", |e| {
        if !has_attr(e, b":id", &target.rid) {
            return Ok(Some(e.to_owned()));
        }
        set_attribute(e, "name", new_name).map(Some)
    })?;
    let rewrite = |f: &str| rename_in_formula(f, old_name, new_name);
    let workbook = map_formula_text(&renamed, rewrite)?.unwrap_or(renamed);

    let mut replacements = Vec::new();
    for part in formula_parts(&archive) {
        let xml = read_zip_entry(&mut archive, &part)?;
        if let Some(new_xml) = map_formula_text(&xml, rewrite)? {
            replacements.push((part, new_xml));
        }
    }
    replacements.push(("xl/workbook.xml".to_string(), workbook));
    let replacements: Vec<(&str, Vec<u8>)> = replacements.iter().map(|(p, x)| (p.as_str(), x.clone())).collect();
    write_xlsx_replacing_entries(&mut archive, &replacements, &[])
}

/// Xoá sheet: gỡ <sheet> khỏi workbook.xml, <Relationship> khỏi rels,
/// <Override> khỏi Content_Types, bỏ sheetN.xml + .rels + calcChain, chỉnh
/// activeTab / definedName. Không cho xoá sheet cuối hoặc sheet đang được
/// công thức khác tham chiếu.
pub fn delete_sheet<R: Read + Seek>(
    mut archive: ZipArchive<R>,
    entries: &[SheetEntry],
    target_name: &str,
    workbook_xml: &[u8],
    rels_xml: &[u8],
    content_types_xml: &[u8],
) -> AppResult<Vec<u8>> {
    if entries.len() == 1 {
        bail!("Cannot delete last sheet");
    }
    let index = entries
        .iter()
        .position(|e| e.name == target_name)
        .ok_or_else(|| crate::error::AppError(format!("Sheet not found: {target_name}")))?;
    let target = &entries[index];
    let refers = |f: &str| rename_in_formula(f, target_name, "?").is_some();

    for other in entries.iter().filter(|e| e.path != target.path) {
        let xml = read_zip_entry(&mut archive, &other.path)?;
        if map_formula_text(&xml, |f| refers(f).then(String::new))?.is_some() {
            bail!("Cannot delete {target_name}: formulas in sheet {} refer to it", other.name);
        }
    }

    let workbook = edit_elements(workbook_xml, b"sheet", |e| {
        Ok((!has_attr(e, b":id", &target.rid)).then(|| e.to_owned()))
    })?;
    // Tab đang chọn: lùi lại nếu nằm sau sheet bị xoá, không vượt sheet cuối.
    let last = entries.len() - 2;
    let workbook = edit_elements(&workbook, b"workbookView", |e| {
        let mut tag = e.to_owned();
        for key in ["activeTab", "firstSheet"] {
            if let Some(v) = attribute(&tag, key).and_then(|v| v.parse::<usize>().ok()) {
                let v = if v > index { v - 1 } else { v }.min(last);
                tag = set_attribute(&tag, key, &v.to_string())?;
            }
        }
        Ok(Some(tag))
    })?;
    let workbook = remove_defined_names(&workbook, index, refers)?;

    let is_calc_chain = |e: &BytesStart, key: &str| attribute(e, key).is_some_and(|v| v.ends_with("calcChain.xml"));
    let rels = edit_elements(rels_xml, b"Relationship", |e| {
        let drop = attribute(e, "Id").as_deref() == Some(target.rid.as_str()) || is_calc_chain(e, "Target");
        Ok((!drop).then(|| e.to_owned()))
    })?;
    let part_name = format!("/{}", target.path);
    let content_types = edit_elements(content_types_xml, b"Override", |e| {
        let drop = attribute(e, "PartName").as_deref() == Some(part_name.as_str()) || is_calc_chain(e, "PartName");
        Ok((!drop).then(|| e.to_owned()))
    })?;

    write_xlsx_replacing_entries(
        &mut archive,
        &[
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", rels),
            ("[Content_Types].xml", content_types),
        ],
        &[target.path.as_str(), rels_of(&target.path).as_str(), "xl/calcChain.xml"],
    )
}

/// Đổi `Old!` / `'Old'!` trong 1 công thức; None nếu không có gì khớp.
fn rename_in_formula(formula: &str, old: &str, new: &str) -> Option<String> {
    let old = old.to_lowercase();
    let replacement = format!("'{}'", new.replace('\'', "''"));
    let chars: Vec<char> = formula.chars().collect();
    let is_name = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.');
    let (mut out, mut changed, mut i) = (String::new(), false, 0);
    while i < chars.len() {
        let c = chars[i];
        let start = i;
        let name: String;
        if c == '"' {
            i += 1;
            while i < chars.len() && chars[i] != '"' {
                i += 1;
            }
            i = (i + 1).min(chars.len());
            out.extend(&chars[start..i]);
            continue;
        } else if c == '\'' {
            i += 1;
            while i < chars.len() && (chars[i] != '\'' || chars.get(i + 1) == Some(&'\'')) {
                i += if chars[i] == '\'' { 2 } else { 1 };
            }
            let inner: String = chars[start + 1..i.min(chars.len())].iter().collect();
            name = inner.replace("''", "'");
            i = (i + 1).min(chars.len());
        } else if is_name(c) {
            while i < chars.len() && is_name(chars[i]) {
                i += 1;
            }
            // "[1]Sheet!A1" là sheet của file khác.
            let external = start > 0 && chars[start - 1] == ']';
            name = if external { String::new() } else { chars[start..i].iter().collect() };
        } else {
            out.push(c);
            i += 1;
            continue;
        }
        if chars.get(i) == Some(&'!') && name.to_lowercase() == old {
            out.push_str(&replacement);
            changed = true;
        } else {
            out.extend(&chars[start..i]);
        }
    }
    changed.then_some(out)
}

// ----------------------------------------------------------------------------
// Helpers XML cấp thấp
// ----------------------------------------------------------------------------

/// Sinh r:id mới chưa tồn tại trong rels.xml, dạng "rIdN".
fn next_free_rid(rels_xml: &[u8]) -> AppResult<String> {
    let mut max_n = 0u32;
    let mut reader = quick_xml::reader::Reader::from_reader(rels_xml);
    let mut buf = Vec::new();
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Empty(e) | Event::Start(e) if e.local_name().as_ref() == b"Relationship" => {
                for a in e.attributes().filter_map(|a| a.ok()) {
                    if a.key.as_ref() == b"Id" {
                        if let Ok(val) = a.unescape_value() {
                            if let Some(num) = val.strip_prefix("rId").and_then(|s| s.parse::<u32>().ok()) {
                                max_n = max_n.max(num);
                            }
                        }
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(format!("rId{}", max_n + 1))
}

fn add_sheet_to_workbook_xml(
    xml: &[u8],
    name: &str,
    rid: &str,
    sheet_id: u32,
) -> AppResult<Vec<u8>> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Eof => break,
            Event::End(e) if e.local_name().as_ref() == b"sheets" => {
                // Chèn <sheet> mới ngay trước </sheets>
                let mut new_sheet = BytesStart::new("sheet");
                new_sheet.push_attribute(("name", name));
                let sheet_id_str = sheet_id.to_string();
                new_sheet.push_attribute(("sheetId", sheet_id_str.as_str()));
                new_sheet.push_attribute(("r:id", rid));
                writer.write_event(Event::Empty(new_sheet))?;
                writer.write_event(Event::End(e))?;
            }
            other => {
                writer.write_event(other)?;
            }
        }
        buf.clear();
    }

    Ok(writer.into_inner())
}

fn add_relationship_to_rels(xml: &[u8], rid: &str, target: &str) -> AppResult<Vec<u8>> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Eof => break,
            Event::End(e) if e.local_name().as_ref() == b"Relationships" => {
                let mut rel = BytesStart::new("Relationship");
                rel.push_attribute(("Id", rid));
                rel.push_attribute((
                    "Type",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                ));
                rel.push_attribute(("Target", target));
                writer.write_event(Event::Empty(rel))?;
                writer.write_event(Event::End(e))?;
            }
            other => {
                writer.write_event(other)?;
            }
        }
        buf.clear();
    }

    Ok(writer.into_inner())
}

fn add_override_to_content_types(xml: &[u8], part_name: &str) -> AppResult<Vec<u8>> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Eof => break,
            Event::End(e) if e.local_name().as_ref() == b"Types" => {
                let mut ov = BytesStart::new("Override");
                ov.push_attribute(("PartName", part_name));
                ov.push_attribute((
                    "ContentType",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                ));
                writer.write_event(Event::Empty(ov))?;
                writer.write_event(Event::End(e))?;
            }
            other => {
                writer.write_event(other)?;
            }
        }
        buf.clear();
    }

    Ok(writer.into_inner())
}

fn attribute(e: &BytesStart, key: &str) -> Option<String> {
    e.attributes()
        .filter_map(|a| a.ok())
        .find(|a| a.key.as_ref() == key.as_bytes())
        .and_then(|a| a.unescape_value().ok().map(|v| v.into_owned()))
}

/// Có attribute kết thúc bằng `suffix` (vd "r:id") mang giá trị `value`.
fn has_attr(e: &BytesStart, suffix: &[u8], value: &str) -> bool {
    e.attributes()
        .filter_map(|a| a.ok())
        .any(|a| a.key.as_ref().ends_with(suffix) && a.unescape_value().map(|v| v == value).unwrap_or(false))
}

fn set_attribute(e: &BytesStart, key: &str, value: &str) -> AppResult<BytesStart<'static>> {
    let mut tag = BytesStart::new(String::from_utf8(e.name().as_ref().to_vec())?);
    for a in e.attributes() {
        let a = a?;
        let k = String::from_utf8(a.key.as_ref().to_vec())?;
        let v = if k == key { value.to_string() } else { a.unescape_value()?.into_owned() };
        tag.push_attribute((k.as_str(), v.as_str()));
    }
    Ok(tag)
}

/// Sửa (Some) hoặc xoá (None) mọi element `local`, cả dạng <x/> lẫn <x></x>.
fn edit_elements(
    xml: &[u8],
    local: &[u8],
    mut edit: impl FnMut(&BytesStart) -> AppResult<Option<BytesStart<'static>>>,
) -> AppResult<Vec<u8>> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Eof => break,
            Event::Empty(e) if e.local_name().as_ref() == local => {
                if let Some(tag) = edit(&e)? {
                    writer.write_event(Event::Empty(tag))?;
                }
            }
            Event::Start(e) if e.local_name().as_ref() == local => match edit(&e)? {
                Some(tag) => writer.write_event(Event::Start(tag))?,
                None => {
                    reader.read_to_end_into(e.name(), &mut Vec::new())?;
                }
            },
            other => writer.write_event(other)?,
        }
        buf.clear();
    }

    Ok(writer.into_inner())
}

/// Áp `map` lên text của <f> và <definedName>; None nếu không đổi gì.
fn map_formula_text(xml: &[u8], map: impl Fn(&str) -> Option<String>) -> AppResult<Option<Vec<u8>>> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();
    let (mut inside, mut changed) = (false, false);
    let formula = |name: &[u8]| name == b"f" || name == b"definedName";

    loop {
        let event = reader.read_event_into(&mut buf)?;
        match &event {
            Event::Eof => break,
            Event::Start(e) if formula(e.local_name().as_ref()) => inside = true,
            Event::End(e) if formula(e.local_name().as_ref()) => inside = false,
            Event::Text(t) if inside => {
                if let Some(new) = map(&t.unescape()?) {
                    changed = true;
                    writer.write_event(Event::Text(BytesText::new(&new)))?;
                    buf.clear();
                    continue;
                }
            }
            _ => {}
        }
        writer.write_event(event)?;
        buf.clear();
    }

    Ok(changed.then(|| writer.into_inner()))
}

/// Bỏ definedName của sheet bị xoá (hoặc trỏ tới nó), dồn localSheetId.
fn remove_defined_names(xml: &[u8], index: usize, refers: impl Fn(&str) -> bool) -> AppResult<Vec<u8>> {
    let mut reader = quick_xml::reader::Reader::from_reader(xml);
    reader.trim_text(false);
    let mut writer = Writer::new(Vec::new());
    let mut buf = Vec::new();

    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Eof => break,
            Event::Start(e) if e.local_name().as_ref() == b"definedName" => {
                let local = attribute(&e, "localSheetId").and_then(|v| v.parse::<usize>().ok());
                let text = reader.read_text(e.name())?.into_owned();
                let value = quick_xml::escape::unescape(&text)
                    .map(|v| v.into_owned())
                    .unwrap_or_else(|_| text.clone());
                if local == Some(index) || refers(&value) {
                    buf.clear();
                    continue;
                }
                let tag = match local {
                    Some(l) if l > index => set_attribute(&e, "localSheetId", &(l - 1).to_string())?,
                    _ => e.to_owned(),
                };
                let end = tag.to_end().into_owned();
                writer.write_event(Event::Start(tag))?;
                writer.write_event(Event::Text(BytesText::from_escaped(text)))?;
                writer.write_event(Event::End(end))?;
            }
            other => writer.write_event(other)?,
        }
        buf.clear();
    }

    Ok(writer.into_inner())
}

/// Đọc toàn bộ workbook.xml / rels / content types cùng lúc, dùng chung bởi
/// các hàm quản lý sheet ở trên.
pub fn read_workbook_parts<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
) -> AppResult<(Vec<u8>, Vec<u8>, Vec<u8>)> {
    let workbook_xml = read_zip_entry(archive, "xl/workbook.xml")?;
    let rels_xml = read_zip_entry(archive, "xl/_rels/workbook.xml.rels")?;
    let content_types_xml = read_zip_entry(archive, "[Content_Types].xml")?;
    Ok((workbook_xml, rels_xml, content_types_xml))
}
