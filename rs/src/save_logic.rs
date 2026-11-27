//! Áp bảng ASCII user đã sửa lên SheetData gốc.
//!
//! Dòng mới được căn với dòng cũ (LCS) nên chèn/xoá/di chuyển dòng vẫn giữ
//! công thức, style, merge của đúng dòng đó; ô không đổi giữ nguyên dữ liệu
//! gốc (kiểu số, shared string...).

use std::collections::{BTreeMap, HashMap};

use crate::display::{build_display_plan, col_map_per_row, escape_newlines, unescape_cell};
use crate::error::{AppError, AppResult};
use crate::model::{MergeRange, SheetData};
use crate::table::{is_border, parse_ascii};

pub fn apply_ascii_table(original: &SheetData, ascii_lines: &[String]) -> AppResult<SheetData> {
    if let Some(i) = ascii_lines
        .iter()
        .position(|l| !l.trim().is_empty() && !l.starts_with(['|', '+']))
    {
        return Err(AppError(format!("NOT saved: line {} is outside the table", i + 1)));
    }
    // Dòng nội dung thiếu '|' cuối sẽ mất ô cuối cùng.
    if let Some(i) = ascii_lines.iter().position(|l| {
        let l = l.trim_end();
        !l.is_empty() && !is_border(l) && !(l.starts_with('|') && l.ends_with('|') && !l.ends_with("\\|"))
    }) {
        return Err(AppError(format!("NOT saved: line {} must start and end with '|'", i + 1)));
    }
    let new_rows = parse_ascii(ascii_lines);
    if new_rows.is_empty() {
        return Err(AppError("NOT saved: no table rows in buffer".to_string()));
    }

    let plan = build_display_plan(&original.merges);
    let mapping = col_map_per_row(&plan, original.max_row.max(1), original.max_col.max(1));

    // Ô cũ có đang hiển thị đúng là `text` không (giá trị hoặc "=công thức").
    let same = |row: u32, col: u32, text: &str| -> bool {
        let hidden = plan.skip.contains(&(row, col));
        let value = if hidden { "" } else { original.get(row, col).unwrap_or("") };
        // parse_ascii đã bỏ escape '|', chỉ còn escape newline.
        let shown = escape_newlines(value);
        text == shown.trim()
            || (!hidden
                && text.strip_prefix('=').is_some_and(|f| {
                    original.formulas.get(&(row, col)).is_some_and(|o| o.trim() == f)
                }))
    };
    let score = |old: usize, new: &[String]| -> usize {
        mapping[old].iter().zip(new).filter(|(c, t)| same(old as u32 + 1, **c, t)).count()
    };
    let equal = |old: usize, new: usize| {
        mapping[old].len() == new_rows[new].len() && score(old, &new_rows[new]) == mapping[old].len()
    };
    let source = align_rows(mapping.len(), new_rows.len(), equal, |o, n| score(o, &new_rows[n]));

    // dòng cũ -> dòng mới (1-based)
    let moved: HashMap<u32, u32> = source
        .iter()
        .enumerate()
        .filter_map(|(n, o)| o.map(|o| (o as u32 + 1, n as u32 + 1)))
        .collect();
    let old_count = mapping.len() as u32;
    let shifted = (1..=old_count).any(|r| moved.get(&r) != Some(&r));
    // Dòng của ref trong công thức. Dòng bị xoá: đầu vùng co xuống dòng còn
    // lại kế tiếp, cuối vùng co lên dòng còn lại phía trước (kẻo vùng ăn luôn
    // ô tổng -> #CIRCULAR!).
    // ponytail: ref đơn / cả vùng bị xoá -> dòng kế tiếp; Excel ra #REF!.
    let ref_row = |r: u32, start: Option<u32>| -> u32 {
        if r > old_count {
            return (r as i64 + new_rows.len() as i64 - old_count as i64).max(1) as u32;
        }
        start
            .and_then(|s| (s..=r).rev().find_map(|x| moved.get(&x).copied()))
            .or_else(|| (r..=old_count).find_map(|x| moved.get(&x).copied()))
            .unwrap_or(new_rows.len() as u32)
    };

    let mut sheet = SheetData {
        styles: original.styles.clone(),
        source: original.source.clone(),
        ..SheetData::default()
    };
    fn carry<T: Clone>(from: &BTreeMap<(u32, u32), T>, moved: &HashMap<u32, u32>) -> BTreeMap<(u32, u32), T> {
        from.iter()
            .filter_map(|(&(r, c), v)| moved.get(&r).map(|&n| ((n, c), v.clone())))
            .collect()
    }
    sheet.cells = carry(&original.cells, &moved);
    sheet.cell_style_id = carry(&original.cell_style_id, &moved);
    sheet.formulas = carry(&original.formulas, &moved);
    sheet.orig = carry(&original.orig, &moved);
    sheet.row_attrs = original
        .row_attrs
        .iter()
        .filter_map(|(r, v)| moved.get(r).map(|&n| (n, v.clone())))
        .collect();
    // Dòng trống có định dạng nằm dưới vùng dữ liệu dời theo.
    for (&r, v) in original.row_attrs.range(old_count + 1..) {
        sheet.row_attrs.insert(ref_row(r, None), v.clone());
    }
    if shifted {
        for f in sheet.formulas.values_mut() {
            *f = crate::formula::remap_formula_rows(f, ref_row);
        }
    }
    for m in &original.merges {
        let rows: Vec<u32> = (m.min_row..=m.max_row).filter_map(|r| moved.get(&r).copied()).collect();
        let (Some(&min_row), Some(&max_row)) = (rows.iter().min(), rows.iter().max()) else { continue };
        if min_row != max_row || m.min_col != m.max_col {
            sheet.merges.push(MergeRange { min_row, max_row, ..m.clone() });
        }
    }

    let mut max_col = 0u32;
    for (i, row) in new_rows.iter().enumerate() {
        let row_num = i as u32 + 1;
        let src = source[i];
        let cols: Vec<u32> = match src {
            Some(o) => mapping[o].clone(),
            None => (1..=row.len() as u32).collect(),
        };
        let last = cols.last().copied().unwrap_or(0);
        for (k, text) in row.iter().enumerate() {
            let col = cols.get(k).copied().unwrap_or(last + (k - cols.len()) as u32 + 1);
            max_col = max_col.max(col);
            if src.is_some_and(|o| same(o as u32 + 1, col, text)) {
                continue;
            }
            let key = (row_num, col);
            match text.strip_prefix('=') {
                // công thức mới; giá trị được evaluate_all tính lại bên dưới
                Some(f) => {
                    sheet.formulas.insert(key, f.to_string());
                    sheet.set(row_num, col, text.clone());
                }
                None => {
                    sheet.formulas.remove(&key);
                    sheet.set(row_num, col, unescape_cell(text));
                }
            }
        }
        // user xoá bớt ô trên dòng này
        for &col in cols.iter().skip(row.len()) {
            sheet.cells.remove(&(row_num, col));
            sheet.formulas.remove(&(row_num, col));
        }
    }
    // cột bị xoá khỏi mọi dòng -> bỏ luôn dữ liệu/style của cột đó
    let max_col = sheet.merges.iter().map(|m| m.max_col).fold(max_col, u32::max);
    sheet.cells.retain(|k, _| k.1 <= max_col);
    sheet.formulas.retain(|k, _| k.1 <= max_col);
    sheet.cell_style_id.retain(|k, _| k.1 <= max_col);
    sheet.orig.retain(|k, _| k.1 <= max_col);
    sheet.max_row = new_rows.len() as u32;
    sheet.max_col = max_col;
    sheet.recompute_bounds();

    crate::formula::evaluate_all(&mut sheet);
    Ok(sheet)
}

/// Với mỗi dòng mới: dòng cũ tương ứng (None = dòng mới chèn).
fn align_rows(
    old: usize,
    new: usize,
    equal: impl Fn(usize, usize) -> bool,
    score: impl Fn(usize, usize) -> usize,
) -> Vec<Option<usize>> {
    let mut out = vec![None; new];
    let mut head = 0;
    while head < old.min(new) && equal(head, head) {
        out[head] = Some(head);
        head += 1;
    }
    let mut tail = 0;
    while tail < old.min(new) - head && equal(old - 1 - tail, new - 1 - tail) {
        out[new - 1 - tail] = Some(old - 1 - tail);
        tail += 1;
    }
    let (a, b) = (old - head - tail, new - head - tail);
    // ponytail: LCS O(a*b) trên phần giữa; đủ cho sửa cục bộ.
    let w = b + 1;
    let mut dp = vec![0u32; (a + 1) * w];
    for i in (0..a).rev() {
        for j in (0..b).rev() {
            dp[i * w + j] = if equal(head + i, head + j) {
                dp[(i + 1) * w + j + 1] + 1
            } else {
                dp[(i + 1) * w + j].max(dp[i * w + j + 1])
            };
        }
    }
    let mut matches = Vec::new();
    let (mut i, mut j) = (0, 0);
    while i < a && j < b {
        if equal(head + i, head + j) {
            matches.push((i, j));
            i += 1;
            j += 1;
        } else if dp[(i + 1) * w + j] >= dp[i * w + j + 1] {
            i += 1;
        } else {
            j += 1;
        }
    }
    matches.push((a, b));
    // Trong mỗi đoạn khác nhau: ghép dòng sửa với dòng cũ giống nhất, giữ thứ tự.
    let (mut i0, mut j0) = (0, 0);
    for (i1, j1) in matches {
        if i1 < a {
            out[head + j1] = Some(head + i1);
        }
        let pairs = (i1 - i0).min(j1 - j0);
        let (mut oi, mut nj) = (i0, j0);
        for k in 0..pairs {
            let left = pairs - k - 1;
            if j1 - j0 <= i1 - i0 {
                let best = (oi..i1 - left)
                    .rev()
                    .max_by_key(|&x| score(head + x, head + nj))
                    .unwrap_or(oi);
                out[head + nj] = Some(head + best);
                oi = best + 1;
                nj += 1;
            } else {
                let best = (nj..j1 - left)
                    .rev()
                    .max_by_key(|&y| score(head + oi, head + y))
                    .unwrap_or(nj);
                out[head + best] = Some(head + oi);
                oi += 1;
                nj = best + 1;
            }
        }
        i0 = i1 + 1;
        j0 = j1 + 1;
    }
    // Dòng bị di chuyển (dd + p): xuất hiện lại y nguyên ở chỗ khác.
    let mut used = vec![false; old];
    out.iter().flatten().for_each(|&o| used[o] = true);
    for n in 0..new {
        if out[n].is_none() {
            if let Some(o) = (0..old).find(|&o| !used[o] && equal(o, n)) {
                out[n] = Some(o);
                used[o] = true;
            }
        }
    }
    out
}

/// Sheet/workbook mới: 1 sheet, 1 ô A1 rỗng.
pub fn empty_sheet() -> SheetData {
    SheetData {
        max_row: 1,
        max_col: 1,
        ..SheetData::default()
    }
}
