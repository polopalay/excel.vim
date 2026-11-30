//! Áp bảng ASCII user đã sửa lên SheetData gốc.
//!
//! Dòng mới được căn với dòng cũ (LCS) nên chèn/xoá/di chuyển dòng vẫn giữ
//! công thức, style, merge của đúng dòng đó; ô không đổi giữ nguyên dữ liệu
//! gốc (kiểu số, shared string...).

use std::collections::{BTreeMap, HashMap, VecDeque};

use crate::display::{build_display_plan, col_map_per_row, escape_newlines, unescape_cell};
use crate::error::{AppError, AppResult};
use crate::model::{MergeRange, SheetData};
use crate::table::{is_border, parse_ascii};
use crate::xlsx_write::looks_numeric;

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
                    original.formulas.get(&(row, col)).is_some_and(|o| escape_newlines(o).trim() == f.trim())
                }))
    };
    let score = |old: usize, new: &[String]| -> usize {
        mapping[old].iter().zip(new).filter(|(c, t)| same(old as u32 + 1, **c, t)).count()
    };
    let equal = |old: usize, new: usize| {
        mapping[old].len() == new_rows[new].len() && score(old, &new_rows[new]) == mapping[old].len()
    };
    // Nội dung dòng cũ ở 2 mode hiển thị (giá trị / công thức), để tra nhanh.
    let old_keys = |old: usize| -> [Vec<String>; 2] {
        let r = old as u32 + 1;
        [false, true].map(|formulas| {
            mapping[old]
                .iter()
                .map(|&c| {
                    if plan.skip.contains(&(r, c)) {
                        return String::new();
                    }
                    let shown = match original.formulas.get(&(r, c)) {
                        Some(f) if formulas => format!("={}", escape_newlines(f)),
                        _ => escape_newlines(original.get(r, c).unwrap_or("")),
                    };
                    shown.trim().to_string()
                })
                .collect()
        })
    };
    let source = align_rows(mapping.len(), &new_rows, equal, |o, n| score(o, &new_rows[n]), old_keys);
    // Ô ghép theo vị trí: đổi số ô chỉ an toàn khi thêm/bớt ở CUỐI dòng,
    // chèn/xoá giữa dòng sẽ làm lệch công thức và style.
    for (n, src) in source.iter().enumerate() {
        let Some(o) = *src else { continue };
        let (cols, row) = (&mapping[o], &new_rows[n]);
        let blank = cols.iter().all(|&c| same(o as u32 + 1, c, "")); // không có gì để lệch
        if cols.len() != row.len() && !blank && !cols.iter().zip(row).all(|(c, t)| same(o as u32 + 1, *c, t)) {
            return Err(AppError(format!(
                "NOT saved: table row {} changed its number of cells (inserting/removing columns is not supported)",
                n + 1
            )));
        }
    }

    // dòng cũ -> dòng mới (1-based)
    let moved: HashMap<u32, u32> = source
        .iter()
        .enumerate()
        .filter_map(|(n, o)| o.map(|o| (o as u32 + 1, n as u32 + 1)))
        .collect();
    let old_count = mapping.len() as u32;
    let shifted = (1..=old_count).any(|r| moved.get(&r) != Some(&r));
    // Dòng mới của dòng cũ `r` (dùng cho ref trong công thức). Đầu vùng bị xoá
    // co xuống dòng còn lại kế tiếp, cuối vùng co lên dòng còn lại phía trước
    // (kẻo vùng ăn luôn ô tổng -> #CIRCULAR!).
    // ponytail: cả vùng bị xoá -> dòng kế tiếp; Excel ra #REF!.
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
    // Ô nằm dưới vùng hiển thị (ô trống chỉ có định dạng ở rất xa) dời theo.
    for (&(r, c), v) in original.orig.range((old_count + 1, 0)..) {
        sheet.orig.insert((ref_row(r, None), c), v.clone());
    }
    for (&(r, c), v) in original.cell_style_id.range((old_count + 1, 0)..) {
        sheet.cell_style_id.insert((ref_row(r, None), c), *v);
    }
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
        for (&key, f) in sheet.formulas.iter_mut() {
            let new = crate::formula::remap_formula_rows(f, |r, start, single| {
                // Ref đơn trỏ vào dòng đã xoá -> #REF! như Excel.
                let deleted = single && r <= old_count && !moved.contains_key(&r);
                (!deleted).then(|| ref_row(r, start))
            });
            // Mất ref (#REF! mới) thì giá trị cache không còn đúng.
            if new != *f && new.matches("#REF!").count() == f.matches("#REF!").count() {
                sheet.shifted_formulas.insert(key, new.clone());
            }
            *f = new;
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
            let covered = sheet.merges.iter().any(|m| {
                (m.min_row..=m.max_row).contains(&row_num)
                    && (m.min_col..=m.max_col).contains(&col)
                    && (m.min_row, m.min_col) != key
            });
            if covered && !text.is_empty() && src.is_some_and(|o| plan.skip.contains(&(o as u32 + 1, col))) {
                return Err(AppError(format!(
                    "NOT saved: table row {} types into a merged cell (type in its first cell or unmerge)",
                    i + 1
                )));
            }
            match text.strip_prefix('=') {
                // công thức mới; giá trị được evaluate_all tính lại bên dưới
                Some(f) => {
                    sheet.formulas.insert(key, unescape_cell(f));
                    sheet.set(row_num, col, unescape_cell(text));
                }
                None => {
                    sheet.formulas.remove(&key);
                    let value = unescape_cell(text);
                    let was_text = sheet.orig.get(&key).is_some_and(|o| {
                        matches!(o.kind.as_deref(), Some("s" | "str" | "inlineStr"))
                    });
                    let value = match value.strip_prefix('\'') {
                        Some(literal) => {
                            sheet.forced_text.insert(key);
                            literal.to_string()
                        }
                        None if !was_text => normalize_input(value),
                        None => value,
                    };
                    sheet.set(row_num, col, value);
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
    // Cột ngoài vùng hiển thị cũ không phải "bị xoá".
    let keep = |c: u32| c <= max_col || c > original.max_col;
    sheet.cells.retain(|k, _| keep(k.1));
    sheet.formulas.retain(|k, _| keep(k.1));
    sheet.cell_style_id.retain(|k, _| keep(k.1));
    sheet.orig.retain(|k, _| keep(k.1));
    sheet.max_row = new_rows.len() as u32;
    sheet.max_col = max_col;
    sheet.recompute_bounds();

    crate::formula::evaluate_all(&mut sheet);
    Ok(sheet)
}

/// Số kiểu Excel gõ tắt (".5", "+5") và true/false -> dạng chuẩn.
fn normalize_input(value: String) -> String {
    if value.eq_ignore_ascii_case("true") || value.eq_ignore_ascii_case("false") {
        return value.to_ascii_uppercase();
    }
    let t = value.strip_prefix('+').unwrap_or(&value);
    let (sign, digits) = t.strip_prefix('-').map_or(("", t), |d| ("-", d));
    let zero = if digits.starts_with('.') { "0" } else { "" };
    let number = format!("{sign}{zero}{digits}");
    if number != value && !digits.starts_with(['+', '-']) && looks_numeric(&number) {
        number
    } else {
        value
    }
}

/// Với mỗi dòng mới: dòng cũ tương ứng (None = dòng mới chèn).
fn align_rows(
    old: usize,
    new_rows: &[Vec<String>],
    equal: impl Fn(usize, usize) -> bool,
    score: impl Fn(usize, usize) -> usize,
    old_keys: impl Fn(usize) -> [Vec<String>; 2],
) -> Vec<Option<usize>> {
    let new = new_rows.len();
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
    // ponytail: LCS O(a*b) tới 4 triệu ô; lớn hơn dùng neo dòng duy nhất.
    let mut matches = if a.saturating_mul(b) <= 4_000_000 {
        lcs(a, b, |i, j| equal(head + i, head + j))
    } else {
        unique_anchors(a, b, |i| old_keys(head + i), &new_rows[head..head + b], |i, j| equal(head + i, head + j))
    };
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
    if out.iter().any(Option::is_none) {
        let mut unused: HashMap<Vec<String>, VecDeque<usize>> = HashMap::new();
        for o in (0..old).filter(|&o| !used[o]) {
            let [values, formulas] = old_keys(o);
            if values != formulas {
                unused.entry(formulas).or_default().push_back(o);
            }
            unused.entry(values).or_default().push_back(o);
        }
        for n in 0..new {
            if out[n].is_some() {
                continue;
            }
            let Some(list) = unused.get_mut(&new_rows[n]) else { continue };
            while let Some(o) = list.pop_front() {
                if !used[o] && equal(o, n) {
                    out[n] = Some(o);
                    used[o] = true;
                    break;
                }
            }
        }
    }
    out
}

fn lcs(a: usize, b: usize, equal: impl Fn(usize, usize) -> bool) -> Vec<(usize, usize)> {
    let w = b + 1;
    let mut dp = vec![0u32; (a + 1) * w];
    for i in (0..a).rev() {
        for j in (0..b).rev() {
            dp[i * w + j] = if equal(i, j) {
                dp[(i + 1) * w + j + 1] + 1
            } else {
                dp[(i + 1) * w + j].max(dp[i * w + j + 1])
            };
        }
    }
    let mut matches = Vec::new();
    let (mut i, mut j) = (0, 0);
    while i < a && j < b {
        if equal(i, j) {
            matches.push((i, j));
            i += 1;
            j += 1;
        } else if dp[(i + 1) * w + j] >= dp[i * w + j + 1] {
            i += 1;
        } else {
            j += 1;
        }
    }
    matches
}

/// Kiểu "patience diff": neo vào các dòng chỉ xuất hiện 1 lần ở cả 2 bên (dãy
/// tăng dài nhất), rồi lan ra các dòng giống nhau liền kề. O(n log n).
fn unique_anchors(
    a: usize,
    b: usize,
    old_keys: impl Fn(usize) -> [Vec<String>; 2],
    new_rows: &[Vec<String>],
    equal: impl Fn(usize, usize) -> bool,
) -> Vec<(usize, usize)> {
    // key -> (dòng cũ duy nhất, số dòng mới trùng)
    let mut seen: HashMap<Vec<String>, (Option<usize>, usize)> = HashMap::new();
    for i in 0..a {
        let [values, formulas] = old_keys(i);
        let formulas = (formulas != values).then_some(formulas);
        for key in std::iter::once(values).chain(formulas) {
            seen.entry(key).and_modify(|e| e.0 = None).or_insert((Some(i), 0));
        }
    }
    for row in new_rows.iter().take(b) {
        if let Some(e) = seen.get_mut(row) {
            e.1 += 1;
        }
    }
    let pairs: Vec<(usize, usize)> = (0..b)
        .filter_map(|j| match seen.get(&new_rows[j]) {
            Some(&(Some(i), 1)) if equal(i, j) => Some((i, j)),
            _ => None,
        })
        .collect();
    // Dãy con tăng dài nhất theo dòng cũ.
    let mut ends: Vec<usize> = Vec::new();
    let mut back: Vec<Option<usize>> = Vec::with_capacity(pairs.len());
    for (k, &(i, _)) in pairs.iter().enumerate() {
        let at = ends.partition_point(|&e| pairs[e].0 < i);
        back.push(at.checked_sub(1).map(|p| ends[p]));
        if at == ends.len() {
            ends.push(k);
        } else {
            ends[at] = k;
        }
    }
    let mut anchors = Vec::new();
    let mut next = ends.last().copied();
    while let Some(k) = next {
        anchors.push(pairs[k]);
        next = back[k];
    }
    anchors.reverse();
    anchors.push((a, b));

    let mut out = Vec::new();
    let (mut i, mut j) = (0, 0);
    for (ai, aj) in anchors {
        while i < ai && j < aj && equal(i, j) {
            out.push((i, j));
            i += 1;
            j += 1;
        }
        let mut before = Vec::new();
        let (mut x, mut y) = (ai, aj);
        while x > i && y > j && equal(x - 1, y - 1) {
            x -= 1;
            y -= 1;
            before.push((x, y));
        }
        out.extend(before.into_iter().rev());
        if ai < a {
            out.push((ai, aj));
        }
        (i, j) = (ai + 1, aj + 1);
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
