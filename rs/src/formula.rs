//! Bộ tính công thức Excel tối giản, viết tay (không dùng crate parser
//! ngoài, đúng tinh thần của toàn bộ project: "viết tay bằng quick-xml để
//! tránh phụ thuộc 1 crate ngoài có API có thể thay đổi") — đủ dùng cho
//! các công thức phổ biến: số học, so sánh, nối chuỗi, tham chiếu
//! cell/range, và 1 bộ hàm cơ bản (SUM, IF, AVERAGE, ...).
//!
//! Đánh giá LƯỜI + GHI NHỚ (lazy + memoized): mỗi cell formula được tính
//! qua `eval_cell`, có cache theo (row,col) và 1 tập `visiting` để phát
//! hiện tham chiếu vòng (circular reference) -> trả "#CIRCULAR!" thay vì
//! đệ quy vô hạn / stack overflow.
//!
//! GIỚI HẠN (xem README phần "Giới hạn" để biết chi tiết khi mở rộng sau):
//! - Không hỗ trợ shared formula (<f t="shared">), tham chiếu sheet khác
//!   (Sheet2!A1), hay named range.
//! - Bộ hàm còn ít: SUM, AVERAGE, MIN, MAX, COUNT, ABS, ROUND, IF, AND, OR,
//!   NOT, CONCAT/CONCATENATE, ROW, COLUMN, DATE, YEAR, MONTH, DAY,
//!   WEEKDAY, TODAY, NOW. Thêm hàm mới chỉ cần sửa `eval_call`.
//! - TODAY()/NOW() dùng giờ UTC của máy chủ (chưa đọc timezone hệ thống),
//!   có thể lệch 1 ngày/giờ so với giờ địa phương gần nửa đêm.
//! - Không áp number format (currency/percent/date) — luôn ra số thô, kể
//!   cả DATE()/TODAY() (trả về SERIAL số, không tự hiển thị dạng dd/mm/yyyy
//!   — muốn xem ngày dễ đọc, dùng thêm DAY()/MONTH()/YEAR()/WEEKDAY() để
//!   ghép chuỗi, hoặc CONCAT chúng lại).

use std::collections::{HashMap, HashSet};

use crate::coord::ref_to_col_row;
use crate::model::SheetData;
use crate::xlsx_write::looks_numeric;

// ----------------------------------------------------------------------------
// Value: kết quả trung gian / cuối cùng của 1 phép tính
// ----------------------------------------------------------------------------

#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    Number(f64),
    Text(String),
    Bool(bool),
    /// Lỗi dạng Excel, ví dụ "#DIV/0!", "#REF!", "#VALUE!", "#NAME?",
    /// "#CIRCULAR!" (không phải mã lỗi chuẩn Excel, nhưng đủ rõ nghĩa).
    Error(String),
    Empty,
}

impl Value {
    fn as_number(&self) -> Result<f64, Value> {
        match self {
            Value::Number(n) => Ok(*n),
            Value::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            Value::Empty => Ok(0.0),
            Value::Text(s) => s
                .trim()
                .parse::<f64>()
                .map_err(|_| Value::Error("#VALUE!".to_string())),
            Value::Error(e) => Err(Value::Error(e.clone())),
        }
    }

    /// Chuyển Value thành text để ghi vào sheet.cells (giống cách Excel
    /// cache kết quả công thức vào <v>).
    pub fn to_display_string(&self) -> String {
        match self {
            Value::Number(n) => format_number(*n),
            Value::Text(s) => s.clone(),
            Value::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            Value::Error(e) => e.clone(),
            Value::Empty => String::new(),
        }
    }
}

/// Format số kiểu Excel: 15 chữ số có nghĩa (0.1+0.2 -> 0.3).
fn format_number(n: f64) -> String {
    if !n.is_finite() {
        return "#NUM!".to_string();
    }
    if n == n.trunc() && n.abs() < 1e15 {
        return format!("{}", n as i64);
    }
    let r: f64 = format!("{n:.14e}").parse().unwrap_or(n);
    if r.abs() >= 1e21 || r.abs() < 1e-9 {
        format!("{r:e}")
    } else {
        format!("{r}")
    }
}

fn truthy(v: &Value) -> bool {
    match v {
        Value::Bool(b) => *b,
        Value::Number(n) => *n != 0.0,
        Value::Text(s) => !s.is_empty() && s.to_uppercase() != "FALSE",
        Value::Empty => false,
        Value::Error(_) => false,
    }
}

/// So sánh kiểu Excel: khác kiểu thì Số < Text < Bool; text không phân biệt
/// hoa/thường; ô rỗng nhận kiểu của vế kia.
fn compare_values(l: &Value, r: &Value) -> std::cmp::Ordering {
    let blank_as = |other: &Value| match other {
        Value::Text(_) => Value::Text(String::new()),
        Value::Bool(_) => Value::Bool(false),
        _ => Value::Number(0.0),
    };
    let l = if *l == Value::Empty { blank_as(r) } else { l.clone() };
    let r = if *r == Value::Empty { blank_as(&l) } else { r.clone() };
    let rank = |v: &Value| match v {
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        _ => 0,
    };
    match (&l, &r) {
        (Value::Number(a), Value::Number(b)) => a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal),
        (Value::Text(a), Value::Text(b)) => a.to_uppercase().cmp(&b.to_uppercase()),
        (Value::Bool(a), Value::Bool(b)) => a.cmp(b),
        _ => rank(&l).cmp(&rank(&r)),
    }
}

/// Lỗi "chưa hỗ trợ": công thức không đổi thì giữ giá trị Excel đã cache.
fn unsupported() -> Value {
    Value::Error("#NAME?".to_string())
}

// ----------------------------------------------------------------------------
// Cell ref (dùng chung cho tokenizer và việc dịch ref)
// ----------------------------------------------------------------------------

fn is_word(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '$' | '_' | '.')
}

/// Cả "từ" là 1 cell ref (A1, $B$12, trong giới hạn XFD1048576)?
/// Trả (cột, cột tuyệt đối, dòng, dòng tuyệt đối).
fn parse_ref(word: &str) -> Option<(u32, bool, u32, bool)> {
    let col_abs = word.starts_with('$');
    let rest = word.strip_prefix('$').unwrap_or(word);
    let n = rest.find(|c: char| !c.is_ascii_alphabetic())?;
    let (letters, rest) = rest.split_at(n);
    let row_abs = rest.starts_with('$');
    let digits = rest.strip_prefix('$').unwrap_or(rest);
    if !(1..=3).contains(&letters.len()) || digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let col = crate::coord::letters_to_col(letters);
    let row: u32 = digits.parse().ok()?;
    (col <= 16384 && (1..=1_048_576).contains(&row)).then_some((col, col_abs, row, row_abs))
}

// ----------------------------------------------------------------------------
// Tokenizer
// ----------------------------------------------------------------------------

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Num(f64),
    Str(String),
    Ref(String),   // "A1" (đã bỏ dấu $ tuyệt đối)
    Ident(String), // tên hàm (SUM...) hoặc literal TRUE/FALSE
    LParen,
    RParen,
    Comma,
    Colon,
    Plus,
    Minus,
    Star,
    Slash,
    Caret,
    Amp,
    Percent,
    RefError,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

/// Tách 1 chuỗi formula (KHÔNG có dấu "=" đầu) thành danh sách token.
fn tokenize(src: &str) -> Result<Vec<Tok>, Value> {
    let chars: Vec<char> = src.chars().collect();
    let mut i = 0;
    let mut out = Vec::new();
    while i < chars.len() {
        let c = chars[i];
        match c {
            ' ' | '\t' => i += 1,
            '(' => {
                out.push(Tok::LParen);
                i += 1;
            }
            ')' => {
                out.push(Tok::RParen);
                i += 1;
            }
            ',' => {
                out.push(Tok::Comma);
                i += 1;
            }
            ':' => {
                out.push(Tok::Colon);
                i += 1;
            }
            '+' => {
                out.push(Tok::Plus);
                i += 1;
            }
            '-' => {
                out.push(Tok::Minus);
                i += 1;
            }
            '*' => {
                out.push(Tok::Star);
                i += 1;
            }
            '/' => {
                out.push(Tok::Slash);
                i += 1;
            }
            '^' => {
                out.push(Tok::Caret);
                i += 1;
            }
            '&' => {
                out.push(Tok::Amp);
                i += 1;
            }
            '%' => {
                out.push(Tok::Percent);
                i += 1;
            }
            '=' => {
                out.push(Tok::Eq);
                i += 1;
            }
            '<' => {
                if chars.get(i + 1) == Some(&'>') {
                    out.push(Tok::Ne);
                    i += 2;
                } else if chars.get(i + 1) == Some(&'=') {
                    out.push(Tok::Le);
                    i += 2;
                } else {
                    out.push(Tok::Lt);
                    i += 1;
                }
            }
            '>' => {
                if chars.get(i + 1) == Some(&'=') {
                    out.push(Tok::Ge);
                    i += 2;
                } else {
                    out.push(Tok::Gt);
                    i += 1;
                }
            }
            '"' => {
                let mut s = String::new();
                i += 1;
                while i < chars.len() {
                    if chars[i] == '"' {
                        if chars.get(i + 1) != Some(&'"') {
                            break;
                        }
                        i += 1; // "" = 1 dấu nháy trong chuỗi
                    }
                    s.push(chars[i]);
                    i += 1;
                }
                if i >= chars.len() {
                    return Err(unsupported());
                }
                i += 1;
                out.push(Tok::Str(s));
            }
            '#' if chars[i..].starts_with(&['#', 'R', 'E', 'F', '!']) => {
                out.push(Tok::RefError);
                i += 5;
            }
            '0'..='9' | '.' => {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                // hỗ trợ ký hiệu khoa học: 1e10, 2.5E-3
                if i < chars.len() && (chars[i] == 'e' || chars[i] == 'E') {
                    let mut j = i + 1;
                    if j < chars.len() && (chars[j] == '+' || chars[j] == '-') {
                        j += 1;
                    }
                    if j < chars.len() && chars[j].is_ascii_digit() {
                        while j < chars.len() && chars[j].is_ascii_digit() {
                            j += 1;
                        }
                        i = j;
                    }
                }
                let num_str: String = chars[start..i].iter().collect();
                let n = num_str
                    .parse::<f64>()
                    .map_err(|_| Value::Error("#VALUE!".to_string()))?;
                out.push(Tok::Num(n));
            }
            '$' | '_' | 'a'..='z' | 'A'..='Z' => {
                let start = i;
                while i < chars.len() && is_word(chars[i]) {
                    i += 1;
                }
                let word: String = chars[start..i].iter().collect();
                match parse_ref(&word) {
                    Some(_) if chars.get(i) != Some(&'(') => {
                        out.push(Tok::Ref(word.replace('$', "").to_uppercase()));
                    }
                    _ => {
                        let name = word.to_uppercase();
                        let name = name.strip_prefix("_XLFN.").unwrap_or(&name);
                        out.push(Tok::Ident(name.to_string()));
                    }
                }
            }
            _ => return Err(Value::Error("#NAME?".to_string())),
        }
    }
    Ok(out)
}

// ----------------------------------------------------------------------------
// Parser (recursive descent) -> AST
// ----------------------------------------------------------------------------

#[derive(Debug, Clone)]
enum Expr {
    Num(f64),
    Str(String),
    Bool(bool),
    RefError,
    CellRef(String),
    RangeRef(String, String),
    Neg(Box<Expr>),
    BinOp(Tok, Box<Expr>, Box<Expr>),
    Call(String, Vec<Expr>),
}

struct Parser {
    toks: Vec<Tok>,
    pos: usize,
}

impl Parser {
    fn peek(&self) -> Option<&Tok> {
        self.toks.get(self.pos)
    }

    fn next(&mut self) -> Option<Tok> {
        let t = self.toks.get(self.pos).cloned();
        self.pos += 1;
        t
    }

    // Thứ tự ưu tiên (thấp -> cao):
    //   so sánh (=,<>,<,<=,>,>=) < nối chuỗi (&) < +- < */ < ^ < unary -/+ < %
    fn parse_expr(&mut self) -> Result<Expr, Value> {
        let mut left = self.parse_concat()?;
        while matches!(
            self.peek(),
            Some(Tok::Eq | Tok::Ne | Tok::Lt | Tok::Le | Tok::Gt | Tok::Ge)
        ) {
            let op = self.next().unwrap();
            let right = self.parse_concat()?;
            left = Expr::BinOp(op, Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_concat(&mut self) -> Result<Expr, Value> {
        let mut left = self.parse_additive()?;
        while matches!(self.peek(), Some(Tok::Amp)) {
            self.next();
            let right = self.parse_additive()?;
            left = Expr::BinOp(Tok::Amp, Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_additive(&mut self) -> Result<Expr, Value> {
        let mut left = self.parse_mult()?;
        while matches!(self.peek(), Some(Tok::Plus | Tok::Minus)) {
            let op = self.next().unwrap();
            let right = self.parse_mult()?;
            left = Expr::BinOp(op, Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_mult(&mut self) -> Result<Expr, Value> {
        let mut left = self.parse_power()?;
        while matches!(self.peek(), Some(Tok::Star | Tok::Slash)) {
            let op = self.next().unwrap();
            let right = self.parse_power()?;
            left = Expr::BinOp(op, Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_power(&mut self) -> Result<Expr, Value> {
        let mut left = self.parse_unary()?;
        // Excel: ^ kết hợp trái (2^3^2 = 64).
        while matches!(self.peek(), Some(Tok::Caret)) {
            self.next();
            let right = self.parse_unary()?;
            left = Expr::BinOp(Tok::Caret, Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_unary(&mut self) -> Result<Expr, Value> {
        if matches!(self.peek(), Some(Tok::Minus)) {
            self.next();
            return Ok(Expr::Neg(Box::new(self.parse_unary()?)));
        }
        if matches!(self.peek(), Some(Tok::Plus)) {
            self.next();
            return self.parse_unary();
        }
        self.parse_postfix()
    }

    /// Hậu tố "%" (ví dụ 50% = 0.5) — quy về phép chia /100.
    fn parse_postfix(&mut self) -> Result<Expr, Value> {
        let mut e = self.parse_primary()?;
        while matches!(self.peek(), Some(Tok::Percent)) {
            self.next();
            e = Expr::BinOp(Tok::Slash, Box::new(e), Box::new(Expr::Num(100.0)));
        }
        Ok(e)
    }

    fn parse_primary(&mut self) -> Result<Expr, Value> {
        match self.next() {
            Some(Tok::Num(n)) => Ok(Expr::Num(n)),
            Some(Tok::Str(s)) => Ok(Expr::Str(s)),
            Some(Tok::RefError) => Ok(Expr::RefError),
            Some(Tok::Ref(r)) => {
                if matches!(self.peek(), Some(Tok::Colon)) {
                    self.next();
                    match self.next() {
                        Some(Tok::Ref(r2)) => Ok(Expr::RangeRef(r, r2)),
                        _ => Err(Value::Error("#REF!".to_string())),
                    }
                } else {
                    Ok(Expr::CellRef(r))
                }
            }
            Some(Tok::Ident(name)) => {
                if matches!(self.peek(), Some(Tok::LParen)) {
                    self.next();
                    let mut args = Vec::new();
                    if !matches!(self.peek(), Some(Tok::RParen)) {
                        loop {
                            args.push(self.parse_expr()?);
                            if matches!(self.peek(), Some(Tok::Comma)) {
                                self.next();
                            } else {
                                break;
                            }
                        }
                    }
                    if !matches!(self.next(), Some(Tok::RParen)) {
                        return Err(Value::Error("#NAME?".to_string()));
                    }
                    Ok(Expr::Call(name, args))
                } else if name == "TRUE" {
                    Ok(Expr::Bool(true))
                } else if name == "FALSE" {
                    Ok(Expr::Bool(false))
                } else {
                    // Identifier trơn không phải hàm/TRUE/FALSE -> coi như
                    // named range, CHƯA hỗ trợ.
                    Err(Value::Error("#NAME?".to_string()))
                }
            }
            Some(Tok::LParen) => {
                let e = self.parse_expr()?;
                if !matches!(self.next(), Some(Tok::RParen)) {
                    return Err(Value::Error("#VALUE!".to_string()));
                }
                Ok(e)
            }
            _ => Err(Value::Error("#VALUE!".to_string())),
        }
    }
}

// ----------------------------------------------------------------------------
// Ngày tháng kiểu Excel (date serial)
// ----------------------------------------------------------------------------
//
// Excel lưu MỌI giá trị ngày/giờ dưới dạng 1 số thực (serial): phần nguyên
// = số ngày kể từ 1 "epoch giả" 30/12/1899, phần lẻ = giờ trong ngày
// (0.5 = 12:00 trưa). Dùng epoch 30/12/1899 (thay vì 31/12/1899) là "mẹo"
// chuẩn mà openpyxl/xlrd cũng dùng để tương thích với lỗi nhuận năm 1900
// nổi tiếng của Excel/Lotus 1-2-3 (Excel coi 1900 là năm nhuận — SAI —
// nên có "29/02/1900" ảo, serial 60). Mẹo này cho kết quả ĐÚNG với mọi
// ngày thực tế từ 01/03/1900 trở đi (gần như 100% trường hợp dùng thật),
// chỉ sai 1 ngày trong đúng 59 ngày 01/01-28/02/1900 — không ai dùng tới.

/// Hằng số nổi tiếng: serial Excel của ngày 1970-01-01 (Unix epoch) là
/// 25569 — dùng để chuyển đổi qua lại với SystemTime (vốn tính theo Unix
/// epoch) mà không cần biết chi tiết thuật toán lịch.
const EXCEL_EPOCH_OFFSET: i64 = 25569;

/// Thuật toán "days_from_civil" của Howard Hinnant (lịch Gregorian
/// proleptic, xem http://howardhinnant.github.io/date_algorithms.html) —
/// trả số ngày kể từ 1970-01-01 cho (năm, tháng 1-12, ngày). Không cần
/// crate ngày-giờ ngoài, đúng tinh thần "viết tay" của project.
fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400; // [0, 399]
    let mp = (m + 9) % 12; // [0, 11]: Mar=0, Apr=1, ..., Feb=11
    let doy = (153 * mp + 2) / 5 + d - 1; // [0, 365]
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy; // [0, 146096]
    era * 146097 + doe - 719468
}

/// Đảo ngược days_from_civil: số ngày kể từ 1970-01-01 -> (năm, tháng, ngày).
fn civil_from_days(z: i64) -> (i64, i64, i64) {
    let z = z + 719468;
    let era = if z >= 0 { z } else { z - 146096 } / 146097;
    let doe = z - era * 146097; // [0, 146096]
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365; // [0, 399]
    let y = yoe + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100); // [0, 365]
    let mp = (5 * doy + 2) / 153; // [0, 11]
    let d = doy - (153 * mp + 2) / 5 + 1; // [1, 31]
    let m = if mp < 10 { mp + 3 } else { mp - 9 }; // [1, 12]
    let y = if m <= 2 { y + 1 } else { y };
    (y, m, d)
}

/// (năm, tháng, ngày) -> serial Excel. Tự "chuẩn hoá" tháng/ngày tràn ra
/// ngoài [1,12]/[1,31] giống Excel thật, ví dụ DATE(2024,13,1) =
/// 2025-01-01, DATE(2024,0,1) = 2023-12-01 (mượn/trả năm tương ứng).
fn ymd_to_serial(y: i64, m: i64, d: i64) -> i64 {
    let m0 = m - 1;
    let y = y + m0.div_euclid(12);
    let m = m0.rem_euclid(12) + 1;
    days_from_civil(y, m, d) + EXCEL_EPOCH_OFFSET
}

/// serial Excel -> (năm, tháng, ngày). Bỏ phần lẻ (giờ trong ngày) nếu có.
fn serial_to_ymd(serial: i64) -> (i64, i64, i64) {
    civil_from_days(serial - EXCEL_EPOCH_OFFSET)
}

/// Số thứ tự ngày trong tuần kiểu Excel WEEKDAY(serial, return_type):
/// - return_type 1 (mặc định): 1=Chủ Nhật ... 7=Thứ Bảy
/// - return_type 2: 1=Thứ Hai ... 7=Chủ Nhật
/// - return_type 3: 0=Thứ Hai ... 6=Chủ Nhật
fn weekday_number(serial: i64, return_type: i64) -> i64 {
    let z = serial - EXCEL_EPOCH_OFFSET; // số ngày kể từ 1970-01-01 (Thứ Năm)
    // dow0: 0=Chủ Nhật .. 6=Thứ Bảy. 1970-01-01 là Thứ Năm (dow0=4).
    let dow0 = (((z + 4) % 7) + 7) % 7;
    match return_type {
        2 => ((dow0 + 6) % 7) + 1,
        3 => (dow0 + 6) % 7,
        _ => dow0 + 1,
    }
}

/// Serial ngày hôm nay (KHÔNG có giờ) theo giờ UTC của máy chủ — TODO/giới
/// hạn: chưa đọc timezone hệ thống (tránh phải thêm crate ngày-giờ ngoài),
/// nên gần nửa đêm có thể lệch 1 ngày so với giờ địa phương VN (UTC+7).
fn today_serial() -> i64 {
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0);
    (secs / 86400) as i64 + EXCEL_EPOCH_OFFSET
}

/// Serial ngày + giờ hiện tại (phần lẻ = tỉ lệ trong ngày), cùng giới hạn
/// UTC như today_serial().
fn now_serial() -> f64 {
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0) as i64;
    let days = secs / 86400;
    let frac = (secs % 86400) as f64 / 86400.0;
    (days + EXCEL_EPOCH_OFFSET) as f64 + frac
}

// ----------------------------------------------------------------------------
// Evaluator
// ----------------------------------------------------------------------------

type Cache = HashMap<(u32, u32), Value>;
type Visiting = HashSet<(u32, u32)>;

/// Giá trị 1 cell KHÔNG có formula, cùng kiểu với lúc ghi ra file: chữ vẫn là
/// chữ (kể cả "10"), số/bool theo kiểu gốc hoặc theo cách writer sẽ ghi.
fn literal_value(sheet: &SheetData, key: (u32, u32)) -> Value {
    let s = sheet.get(key.0, key.1).unwrap_or("");
    if s.is_empty() {
        return Value::Empty;
    }
    if sheet.forced_text.contains(&key) {
        return Value::Text(s.to_string());
    }
    let orig = sheet.orig.get(&key);
    let kind = orig.and_then(|o| o.kind.as_deref());
    let was_text = matches!(kind, Some("s" | "str" | "inlineStr"));
    if let Some(o) = orig.filter(|o| o.value == s) {
        if was_text {
            return Value::Text(s.to_string());
        }
        if o.formula.is_none() {
            if kind == Some("e") {
                return Value::Error(s.to_string());
            }
            if let Ok(n) = s.parse::<f64>() {
                return Value::Number(n);
            }
        }
    }
    let text_number = was_text && orig.is_some_and(|o| looks_numeric(&o.value));
    match s {
        "TRUE" => Value::Bool(true),
        "FALSE" => Value::Bool(false),
        _ if !text_number && looks_numeric(s) => {
            s.parse().map(Value::Number).unwrap_or_else(|_| Value::Text(s.to_string()))
        }
        _ => Value::Text(s.to_string()),
    }
}

/// Giá trị Excel đã cache của công thức KHÔNG đổi (hoặc chỉ dời dòng).
fn cached_value(sheet: &SheetData, key: (u32, u32)) -> Option<Value> {
    let o = sheet.orig.get(&key)?;
    let current = sheet.formulas.get(&key);
    if o.formula.is_none() || (o.formula.as_ref() != current && sheet.shifted_formulas.get(&key) != current) {
        return None;
    }
    match o.kind.as_deref() {
        Some("str" | "s" | "inlineStr") => Some(Value::Text(o.value.clone())),
        _ if o.value.is_empty() => None,
        Some("e") => Some(Value::Error(o.value.clone())),
        Some("b") => Some(Value::Bool(o.value == "TRUE")),
        _ => o.value.parse().ok().map(Value::Number),
    }
}

/// Tokenize + parse + eval 1 chuỗi formula (không có dấu "=" đầu) thành
/// Value. Tách riêng khỏi eval_cell() để luồng mượn `cache`/`visiting` rõ
/// ràng, dễ đọc hơn là nhúng 1 closure gọi ngay (IIFE) bên trong eval_cell.
/// `cur_row`/`cur_col` là toạ độ của CHÍNH cell chứa formula này — dùng
/// cho ROW()/COLUMN() không tham số (xem eval_call).
fn eval_formula_text(
    formula: &str,
    sheet: &SheetData,
    cache: &mut Cache,
    visiting: &mut Visiting,
    cur_row: u32,
    cur_col: u32,
) -> Value {
    let toks = match tokenize(formula) {
        Ok(t) => t,
        Err(e) => return e,
    };
    let mut parser = Parser { toks, pos: 0 };
    match parser.parse_expr() {
        // Còn token thừa ("1+2)") hoặc cú pháp lạ -> chưa hỗ trợ.
        Ok(ast) if parser.pos >= parser.toks.len() => eval_expr(&ast, sheet, cache, visiting, cur_row, cur_col),
        _ => unsupported(),
    }
}

/// Tính giá trị của 1 cell (row, col), có cache + phát hiện vòng lặp.
/// Nếu cell có formula trong `sheet.formulas` -> parse + eval công thức đó
/// (đệ quy gọi lại eval_cell cho mọi cell mà công thức tham chiếu tới).
/// Nếu không có formula -> dùng nội dung thô hiện tại trong `sheet.cells`.
fn eval_cell(
    sheet: &SheetData,
    row: u32,
    col: u32,
    cache: &mut Cache,
    visiting: &mut Visiting,
) -> Value {
    if let Some(v) = cache.get(&(row, col)) {
        return v.clone();
    }
    if visiting.contains(&(row, col)) {
        return Value::Error("#CIRCULAR!".to_string());
    }

    // ponytail: đệ quy theo chuỗi phụ thuộc, chặn ở 100k tầng (stack 512MB
    // trong main); đổi sang duyệt bằng stack riêng nếu cần chuỗi dài hơn.
    if visiting.len() >= 100_000 {
        return unsupported();
    }

    let value = if let Some(formula) = sheet.formulas.get(&(row, col)).cloned() {
        visiting.insert((row, col));
        // row, col chính là toạ độ của cell ĐANG chứa formula này -> dùng
        // làm cur_row/cur_col cho ROW()/COLUMN() không tham số bên trong.
        let result = eval_formula_text(&formula, sheet, cache, visiting, row, col);
        visiting.remove(&(row, col));
        match result {
            Value::Empty => Value::Number(0.0), // =Z1 trống -> 0 như Excel
            v if v == unsupported() => cached_value(sheet, (row, col)).unwrap_or(v),
            v => v,
        }
    } else {
        literal_value(sheet, (row, col))
    };

    cache.insert((row, col), value.clone());
    value
}

fn eval_expr(
    e: &Expr,
    sheet: &SheetData,
    cache: &mut Cache,
    visiting: &mut Visiting,
    cur_row: u32,
    cur_col: u32,
) -> Value {
    match e {
        Expr::Num(n) => Value::Number(*n),
        Expr::Str(s) => Value::Text(s.clone()),
        Expr::Bool(b) => Value::Bool(*b),
        Expr::RefError => Value::Error("#REF!".to_string()),
        Expr::Neg(inner) => match eval_expr(inner, sheet, cache, visiting, cur_row, cur_col).as_number() {
            Ok(n) => Value::Number(-n),
            Err(e) => e,
        },
        Expr::CellRef(r) => match ref_to_col_row(r) {
            Ok((c, rr)) => eval_cell(sheet, rr, c, cache, visiting),
            Err(_) => Value::Error("#REF!".to_string()),
        },
        // Range đứng riêng (array formula, implicit intersection) chưa hỗ trợ.
        Expr::RangeRef(..) => unsupported(),
        Expr::BinOp(op, l, r) => {
            let lv = eval_expr(l, sheet, cache, visiting, cur_row, cur_col);
            if let Value::Error(e) = &lv {
                return Value::Error(e.clone());
            }
            let rv = eval_expr(r, sheet, cache, visiting, cur_row, cur_col);
            if let Value::Error(e) = &rv {
                return Value::Error(e.clone());
            }
            apply_binop(op, lv, rv)
        }
        Expr::Call(name, args) => eval_call(name, args, sheet, cache, visiting, cur_row, cur_col),
    }
}

fn apply_binop(op: &Tok, l: Value, r: Value) -> Value {
    match op {
        Tok::Amp => Value::Text(format!("{}{}", l.to_display_string(), r.to_display_string())),
        Tok::Plus | Tok::Minus | Tok::Star | Tok::Slash | Tok::Caret => {
            let (ln, rn) = match (l.as_number(), r.as_number()) {
                (Ok(a), Ok(b)) => (a, b),
                (Err(e), _) | (_, Err(e)) => return e,
            };
            match op {
                Tok::Plus => Value::Number(ln + rn),
                Tok::Minus => Value::Number(ln - rn),
                Tok::Star => Value::Number(ln * rn),
                Tok::Slash => {
                    if rn == 0.0 {
                        Value::Error("#DIV/0!".to_string())
                    } else {
                        Value::Number(ln / rn)
                    }
                }
                Tok::Caret => Value::Number(ln.powf(rn)),
                _ => unreachable!(),
            }
        }
        Tok::Eq | Tok::Ne | Tok::Lt | Tok::Le | Tok::Gt | Tok::Ge => {
            let cmp = compare_values(&l, &r);
            Value::Bool(match op {
                Tok::Eq => cmp == std::cmp::Ordering::Equal,
                Tok::Ne => cmp != std::cmp::Ordering::Equal,
                Tok::Lt => cmp == std::cmp::Ordering::Less,
                Tok::Le => cmp != std::cmp::Ordering::Greater,
                Tok::Gt => cmp == std::cmp::Ordering::Greater,
                Tok::Ge => cmp != std::cmp::Ordering::Less,
                _ => unreachable!(),
            })
        }
        _ => Value::Error("#VALUE!".to_string()),
    }
}

/// "Trải" 1 tham số hàm thành danh sách Value: range (A1:A5) -> nhiều giá
/// trị (mỗi cell 1 phần tử), biểu thức khác -> đúng 1 giá trị. Cho phép
/// SUM(A1:A5, B2, 10) kiểu Excel hoạt động đúng.
fn collect_values(
    e: &Expr,
    sheet: &SheetData,
    cache: &mut Cache,
    visiting: &mut Visiting,
    cur_row: u32,
    cur_col: u32,
) -> Vec<Value> {
    match e {
        Expr::RangeRef(a, b) => {
            let (c1, r1) = ref_to_col_row(a).unwrap_or((0, 0));
            let (c2, r2) = ref_to_col_row(b).unwrap_or((0, 0));
            let mut out = Vec::new();
            // Ngoài vùng dữ liệu toàn ô trống: cắt để =SUM(C1:ZZ200000) không treo.
            for rr in r1.min(r2)..=r1.max(r2).min(sheet.max_row) {
                for cc in c1.min(c2)..=c1.max(c2).min(sheet.max_col) {
                    out.push(eval_cell(sheet, rr, cc, cache, visiting));
                }
            }
            out
        }
        other => vec![eval_expr(other, sheet, cache, visiting, cur_row, cur_col)],
    }
}

fn sum_values(values: &[Value]) -> Value {
    Value::Number(values.iter().filter_map(|v| if let Value::Number(n) = v { Some(*n) } else { None }).sum())
}

fn fold_minmax(values: &[Value], f: impl Fn(f64, f64) -> f64) -> Value {
    let nums = values.iter().filter_map(|v| if let Value::Number(n) = v { Some(*n) } else { None });
    Value::Number(nums.reduce(f).unwrap_or(0.0))
}

/// Tham số của SUM/AVERAGE/MIN/MAX/COUNT: từ ô/vùng chỉ lấy số (và lỗi), còn
/// tham số gõ trực tiếp ("10", TRUE) được đổi sang số — giống Excel.
fn collect_numbers(
    e: &Expr,
    sheet: &SheetData,
    cache: &mut Cache,
    visiting: &mut Visiting,
    cur_row: u32,
    cur_col: u32,
) -> Vec<Value> {
    let values = collect_values(e, sheet, cache, visiting, cur_row, cur_col);
    if matches!(e, Expr::CellRef(_) | Expr::RangeRef(..)) {
        values.into_iter().filter(|v| matches!(v, Value::Number(_) | Value::Error(_))).collect()
    } else {
        values.into_iter().map(|v| v.as_number().map(Value::Number).unwrap_or_else(|e| e)).collect()
    }
}

fn eval_call(
    name: &str,
    args: &[Expr],
    sheet: &SheetData,
    cache: &mut Cache,
    visiting: &mut Visiting,
    cur_row: u32,
    cur_col: u32,
) -> Value {
    // IF cần short-circuit (chỉ eval nhánh được chọn) -> xử lý riêng, KHÔNG
    // đi qua bước "trải toàn bộ tham số" ở dưới (range trong IF không có
    // ý nghĩa "trải", và eval cả 2 nhánh là sai semantics + tốn công vô ích
    // / có thể gây lỗi không đáng có ở nhánh không được chọn).
    if name == "IF" {
        if args.is_empty() {
            return Value::Error("#VALUE!".to_string());
        }
        let cond = eval_expr(&args[0], sheet, cache, visiting, cur_row, cur_col);
        if let Value::Error(e) = &cond {
            return Value::Error(e.clone());
        }
        return if truthy(&cond) {
            args.get(1)
                .map(|e| eval_expr(e, sheet, cache, visiting, cur_row, cur_col))
                .unwrap_or(Value::Bool(true))
        } else {
            args.get(2)
                .map(|e| eval_expr(e, sheet, cache, visiting, cur_row, cur_col))
                .unwrap_or(Value::Bool(false))
        };
    }

    // ponytail: IFERROR không nuốt #NAME? vì ở đây nó nghĩa là "chưa hỗ trợ".
    if name == "IFERROR" {
        if args.len() != 2 {
            return unsupported();
        }
        let v = eval_expr(&args[0], sheet, cache, visiting, cur_row, cur_col);
        return match v {
            Value::Error(_) if v != unsupported() => eval_expr(&args[1], sheet, cache, visiting, cur_row, cur_col),
            v => v,
        };
    }

    // ROW()/COLUMN() cần nhìn trực tiếp vào AST tham số (CellRef/RangeRef)
    // để lấy TOẠ ĐỘ, không phải GIÁ TRỊ của cell đó -> xử lý riêng, không
    // qua bước "trải thành Value" ở dưới (collect_values sẽ làm mất thông
    // tin toạ độ, chỉ còn lại nội dung cell).
    if name == "ROW" || name == "COLUMN" {
        return match args.first() {
            None => Value::Number((if name == "ROW" { cur_row } else { cur_col }) as f64),
            Some(Expr::CellRef(r)) | Some(Expr::RangeRef(r, _)) => match ref_to_col_row(r) {
                Ok((c, rr)) => Value::Number((if name == "ROW" { rr } else { c }) as f64),
                Err(_) => Value::Error("#REF!".to_string()),
            },
            // ROW(10) / ROW("x")... không có nghĩa trong Excel.
            Some(_) => Value::Error("#VALUE!".to_string()),
        };
    }

    const KNOWN: &[&str] = &[
        "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "ABS", "ROUND", "AND", "OR", "NOT", "CONCAT",
        "CONCATENATE", "DATE", "YEAR", "MONTH", "DAY", "WEEKDAY", "TODAY", "NOW",
    ];
    if !KNOWN.contains(&name) {
        return unsupported();
    }
    let numeric = matches!(name, "SUM" | "AVERAGE" | "MIN" | "MAX" | "COUNT");
    let mut flat: Vec<Value> = Vec::new();
    for a in args {
        let values = if numeric {
            collect_numbers(a, sheet, cache, visiting, cur_row, cur_col)
        } else {
            collect_values(a, sheet, cache, visiting, cur_row, cur_col)
        };
        flat.extend(values);
    }
    // COUNT bỏ qua lỗi (trừ "chưa hỗ trợ"); mọi hàm khác lan truyền lỗi.
    if let Some(e) = flat.iter().find(|v| matches!(v, Value::Error(_)) && (name != "COUNT" || **v == unsupported())) {
        return e.clone();
    }

    match name {
        "SUM" => sum_values(&flat),
        "AVERAGE" => match (sum_values(&flat), flat.len()) {
            (_, 0) => Value::Error("#DIV/0!".to_string()),
            (Value::Number(total), n) => Value::Number(total / n as f64),
            (other, _) => other,
        },
        "MIN" => fold_minmax(&flat, f64::min),
        "MAX" => fold_minmax(&flat, f64::max),
        "COUNT" => Value::Number(flat.iter().filter(|v| matches!(v, Value::Number(_))).count() as f64),
        "ABS" => match flat.first().map(Value::as_number) {
            Some(Ok(n)) => Value::Number(n.abs()),
            Some(Err(e)) => e,
            None => Value::Error("#VALUE!".to_string()),
        },
        "ROUND" => {
            let n = flat.first().map(Value::as_number).unwrap_or(Ok(0.0));
            let digits = flat.get(1).map(Value::as_number).unwrap_or(Ok(0.0));
            match (n, digits) {
                (Ok(n), Ok(d)) => {
                    let factor = 10f64.powi(d as i32);
                    Value::Number((n * factor).round() / factor)
                }
                (Err(e), _) | (_, Err(e)) => e,
            }
        }
        "AND" => Value::Bool(flat.iter().all(truthy)),
        "OR" => Value::Bool(flat.iter().any(truthy)),
        "NOT" => Value::Bool(!truthy(flat.first().unwrap_or(&Value::Bool(false)))),
        "CONCAT" | "CONCATENATE" => {
            Value::Text(flat.iter().map(Value::to_display_string).collect::<Vec<_>>().concat())
        }

        // --- Ngày/giờ (xem khối hàm date-serial phía trên evaluate_all) ---
        "DATE" => {
            let y = flat.first().and_then(|v| v.as_number().ok()).unwrap_or(1900.0) as i64;
            let m = flat.get(1).and_then(|v| v.as_number().ok()).unwrap_or(1.0) as i64;
            let d = flat.get(2).and_then(|v| v.as_number().ok()).unwrap_or(1.0) as i64;
            Value::Number(ymd_to_serial(y, m, d) as f64)
        }
        "YEAR" => match flat.first().and_then(|v| v.as_number().ok()) {
            Some(serial) => Value::Number(serial_to_ymd(serial as i64).0 as f64),
            None => Value::Error("#VALUE!".to_string()),
        },
        "MONTH" => match flat.first().and_then(|v| v.as_number().ok()) {
            Some(serial) => Value::Number(serial_to_ymd(serial as i64).1 as f64),
            None => Value::Error("#VALUE!".to_string()),
        },
        "DAY" => match flat.first().and_then(|v| v.as_number().ok()) {
            Some(serial) => Value::Number(serial_to_ymd(serial as i64).2 as f64),
            None => Value::Error("#VALUE!".to_string()),
        },
        "WEEKDAY" => match flat.first().and_then(|v| v.as_number().ok()) {
            Some(serial) => {
                let return_type = flat.get(1).and_then(|v| v.as_number().ok()).unwrap_or(1.0) as i64;
                Value::Number(weekday_number(serial as i64, return_type) as f64)
            }
            None => Value::Error("#VALUE!".to_string()),
        },
        "TODAY" => Value::Number(today_serial() as f64),
        "NOW" => Value::Number(now_serial()),

        _ => unsupported(),
    }
}

/// Tính lại TOÀN BỘ formula trong sheet — gọi sau khi áp dụng nội dung
/// bảng ASCII mới (save_logic::apply_ascii_table), TRƯỚC KHI ghi ra XML.
/// Ghi kết quả hiển thị vào `sheet.cells`, đúng như cách Excel cache giá
/// trị <v> song song với <f>.
pub fn evaluate_all(sheet: &mut SheetData) {
    let mut cache: Cache = HashMap::new();
    let coords: Vec<(u32, u32)> = sheet.formulas.keys().copied().collect();
    for &(row, col) in &coords {
        let mut visiting: Visiting = HashSet::new();
        eval_cell(sheet, row, col, &mut cache, &mut visiting);
    }
    for &(row, col) in &coords {
        if let Some(v) = cache.get(&(row, col)) {
            let mut text = v.to_display_string();
            // Số bằng giá trị cache (tới 15 chữ số) -> giữ nguyên text gốc.
            if let (Value::Number(n), Some(o)) = (v, sheet.orig.get(&(row, col))) {
                let same = matches!(o.kind.as_deref(), None | Some("n"))
                    && o.value.parse::<f64>().is_ok_and(|c| (c - n).abs() <= 2e-15 * c.abs().max(n.abs()));
                if same {
                    text = o.value.clone();
                }
            }
            sheet.set(row, col, text);
        }
    }
}

// ----------------------------------------------------------------------------
// Show Formulas (:ExcelShowFormula) và Apply Formula (:ExcelApplyFormula)
// ----------------------------------------------------------------------------

/// Tạo 1 bản sao SheetData mà các cell CÓ formula sẽ hiển thị TEXT công
/// thức (kèm dấu "=" đầu) thay vì giá trị đã tính — dùng cho mode "hiện
/// công thức" (:ExcelShowFormula, giống Ctrl+` trong Excel). Các cell
/// khác giữ nguyên y nguyên. Merge/style/formulas KHÔNG đổi — chỉ đổi
/// `cells` để hiển thị, nên display.rs/table.rs (đo độ rộng cột theo nội
/// dung) tự động hoạt động đúng mà không cần sửa gì thêm.
pub fn sheet_with_formula_text_shown(sheet: &SheetData) -> SheetData {
    let mut shown = sheet.clone();
    for (&(row, col), text) in &sheet.formulas {
        shown.set(row, col, format!("={text}"));
    }
    shown
}

/// Dịch (shift) mọi cell reference trong 1 chuỗi formula theo
/// (row_delta, col_delta) — dùng cho shared formula và "Apply Formula" (kéo
/// fill handle): phần có "$" giữ nguyên, phần không có "$" bị dịch.
///
/// GIỚI HẠN: không dịch vùng cả cột/dòng (A:A, 1:1); shift ra ngoài biên bị
/// kẹp về 1 thay vì báo #REF!.
pub fn shift_formula_refs(formula: &str, row_delta: i64, col_delta: i64) -> String {
    map_formula_refs(formula, false, |col, col_abs, row, row_abs, _, _| {
        Some((
            if col_abs { col } else { (col as i64 + col_delta).max(1) as u32 },
            if row_abs { row } else { (row as i64 + row_delta).max(1) as u32 },
        ))
    })
}

/// Đổi số dòng của mọi ref trong sheet hiện tại (sau khi chèn/xoá dòng).
/// `row_map(dòng, dòng đầu vùng nếu ref này là cuối vùng, ref đơn?)`;
/// None -> ref thành #REF!.
pub fn remap_formula_rows(formula: &str, row_map: impl Fn(u32, Option<u32>, bool) -> Option<u32>) -> String {
    map_formula_refs(formula, true, |col, _, row, _, start, single| {
        row_map(row, start, single).map(|r| (col, r))
    })
}

/// Gọi `map(cột, cột $, dòng, dòng $, dòng đầu vùng, ref đơn)` cho từng cell
/// ref. Bỏ qua chuỗi "...", tên sheet '...', [cột bảng], tên sheet/hàm/bảng.
fn map_formula_refs(
    formula: &str,
    local_only: bool,
    map: impl Fn(u32, bool, u32, bool, Option<u32>, bool) -> Option<(u32, u32)>,
) -> String {
    // (vị trí ngay sau ref trước, dòng của nó): để biết ref là cuối vùng "A1:B2"
    let mut previous: Option<(usize, u32)> = None;
    // true khi ref đang xét thuộc sheet khác ("Sheet2!A1:B2")
    let mut qualified = false;
    let chars: Vec<char> = formula.chars().collect();
    let mut out = String::with_capacity(formula.len());
    let mut i = 0;
    let mut quote: Option<char> = None;
    let mut brackets = 0usize;

    while i < chars.len() {
        let c = chars[i];
        if quote.is_none() && brackets == 0 && is_word(c) {
            let start = i;
            while i < chars.len() && is_word(chars[i]) {
                i += 1;
            }
            let word: String = chars[start..i].iter().collect();
            let next = chars.get(i).copied();
            let found = parse_ref(&word).filter(|_| !matches!(next, Some('(' | '!' | '[')));
            let Some((col, col_abs, row, row_abs)) = found else {
                out.push_str(&word);
                continue;
            };
            qualified = start > 0 && (chars[start - 1] == '!' || (chars[start - 1] == ':' && qualified));
            let mapped = if local_only && qualified {
                Some((col, row))
            } else {
                let range_start = previous
                    .filter(|&(end, _)| end + 1 == start && chars[end] == ':')
                    .map(|p| p.1);
                let single = range_start.is_none() && next != Some(':');
                map(col, col_abs, row, row_abs, range_start, single)
            };
            previous = Some((i, row));
            let Some((new_col, new_row)) = mapped else {
                out.push_str("#REF!");
                continue;
            };
            if col_abs {
                out.push('$');
            }
            out.push_str(&crate::coord::col_to_letters(new_col));
            if row_abs {
                out.push('$');
            }
            out.push_str(&new_row.to_string());
            continue;
        }
        match quote {
            Some(q) if c == q => quote = None,
            Some(_) => {}
            None if c == '"' || (c == '\'' && brackets == 0) => quote = Some(c),
            None if c == '[' => brackets += 1,
            None if c == ']' => brackets = brackets.saturating_sub(1),
            None => {}
        }
        out.push(c);
        i += 1;
    }

    out
}
