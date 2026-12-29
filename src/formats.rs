// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

use crate::datatype::{Data, DataRef, ExcelDateTime, ExcelDateTimeType};

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum CellFormat {
    Other,
    DateTime,
    TimeDelta,
}

/// Check whether an Excel custom number format is a datetime format.
///
/// Scans the format string's tokens and classifies it as a date/time format,
/// an elapsed-time (duration) format, or any other format.
///
/// # Parameters
///
/// - `format`: The Excel number format code string, for example `"yyyy-mm-dd"`
///
pub fn detect_custom_number_format(format: &str) -> CellFormat {
    let mut escaped = false;
    let mut is_quote = false;
    let mut brackets = 0u8;
    let mut prev = ' ';
    let mut hms = false;
    let mut ap = false;
    // Number of consecutive unescaped `a` chars, as `aaa` and `aaaa` are the
    // day of the week.
    let mut a_run = 0u8;
    // Chars left of a `General` token, which isn't a date.
    let mut skip = 0u8;
    for (i, s) in format.char_indices() {
        if skip > 0 {
            skip -= 1;
            continue;
        }
        if !escaped && !is_quote && brackets == 0 && s.eq_ignore_ascii_case(&'a') {
            a_run += 1;
            if a_run == 3 {
                return CellFormat::DateTime;
            }
        } else {
            a_run = 0;
        }
        match (s, escaped, is_quote, ap, brackets) {
            (_, true, ..) => escaped = false, // if escaped, ignore
            // Inside quotes every char is literal text, including `\`, `_` and `*`.
            ('"', _, true, _, _) => is_quote = false,
            (_, _, true, _, _) => (),
            // `\` escapes, `_` skips width and `*` fills, so the next char is always a literal, not a format token.
            ('_' | '\\' | '*', ..) => escaped = true,
            ('"', _, _, _, _) => is_quote = true,
            (';', ..) => return CellFormat::Other, // first format only
            ('[', ..) => brackets += 1,
            (']', .., 1) if hms => return CellFormat::TimeDelta, // if closing
            (']', ..) => brackets = brackets.saturating_sub(1),
            ('a' | 'A', _, _, false, 0) => ap = true,
            ('p' | 'm' | '/' | 'P' | 'M', _, _, true, 0) => return CellFormat::DateTime,
            // `bb` and `bbbb` are the Buddhist era year.
            (
                'd' | 'm' | 'h' | 'y' | 's' | 'b' | 'D' | 'M' | 'H' | 'Y' | 'S' | 'B',
                _,
                _,
                false,
                0,
            ) => return CellFormat::DateTime,
            // `General` is the general number format, not the `g` era name.
            ('g' | 'G', _, _, _, 0)
                if format
                    .get(i..i + 7)
                    .is_some_and(|w| w.eq_ignore_ascii_case("general")) =>
            {
                skip = 6;
            }
            // `e` is the era year and `g` the era name, but an unescaped `E+`
            // or `E-` is scientific notation.
            ('e' | 'E', _, _, false, 0) if !format[i + 1..].starts_with(['+', '-']) => {
                return CellFormat::DateTime
            }
            ('g' | 'G', _, _, false, 0) => return CellFormat::DateTime,
            _ => {
                if hms && s.eq_ignore_ascii_case(&prev) {
                    // ok ...
                } else {
                    hms = prev == '[' && matches!(s, 'm' | 'h' | 's' | 'M' | 'H' | 'S');
                }
            }
        }
        prev = s;
    }
    CellFormat::Other
}

/// Check whether a built-in number format id is a date/time format.
///
/// The ids and format codes are defined in ECMA-376 section 18.8.30. Ids that
/// are not date or time formats, including custom format ids, return
/// [`CellFormat::Other`].
///
/// # Parameters
///
/// - `id`: The built-in number format id, as its decimal string form,
///   for example `"14"`.
pub fn builtin_format_by_id(id: &str) -> CellFormat {
    match id {
        // mm-dd-yy
        "14" |
        // d-mmm-yy
        "15" |
        // d-mmm
        "16" |
        // mmm-yy
        "17" |
        // h:mm AM/PM
        "18" |
        // h:mm:ss AM/PM
        "19" |
        // h:mm
        "20" |
        // h:mm:ss
        "21" |
        // m/d/yy h:mm
        "22" |
        // mm:ss
        "45" |
        // mmss.0
        "47" => CellFormat::DateTime,
        // East Asian built-in formats vary by locale and include dates and
        // clock times. Both use DateTime, rather than the duration category.
        "27" | "28" | "29" | "30" | "31" | "32" | "33" | "34" | "35" | "36" | "50" | "51"
        | "52" | "53" | "54" | "55" | "56" | "57" | "58" => CellFormat::DateTime,
        // [h]:mm:ss
        "46" => CellFormat::TimeDelta,
        _ => CellFormat::Other
    }
}

// Get the format code string for a builtin number format id.
//
// The ids and format codes are defined in ECMA-376 section 18.8.30. Returns
// `None` for ids that are not built in, such as custom formats and the reserved and
// locale-specific formats.
pub(crate) fn builtin_format_code_by_id(id: u32) -> Option<&'static str> {
    match id {
        0 => Some("General"),
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        // The currency formats depend on the locale. These are the en-US codes
        // that Excel writes.
        5 => Some("\"$\"#,##0_);\\(\"$\"#,##0\\)"),
        6 => Some("\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)"),
        7 => Some("\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)"),
        8 => Some("\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        12 => Some("# ?/?"),
        13 => Some("# ??/??"),
        14 => Some("mm-dd-yy"),
        15 => Some("d-mmm-yy"),
        16 => Some("d-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("m/d/yy h:mm"),
        37 => Some("#,##0 ;(#,##0)"),
        38 => Some("#,##0 ;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        41 => Some("_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)"),
        42 => Some("_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)"),
        43 => Some("_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)"),
        44 => Some("_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mmss.0"),
        48 => Some("##0.0E+0"),
        49 => Some("@"),
        _ => None,
    }
}

/// Check if code corresponds to builtin date format
///
/// See [`builtin_format_by_id`].
///
/// # Parameters
///
/// - `code`: The built-in number format id, for example `14`
///
pub fn builtin_format_by_code(code: u16) -> CellFormat {
    match code {
        14..=22 | 27..=36 | 45 | 47 | 50..=58 => CellFormat::DateTime,
        46 => CellFormat::TimeDelta,
        _ => CellFormat::Other,
    }
}

/// Convert an `i64` cell value to a date/time [`DataRef`] if the cell format
/// is a date or time format. Otherwise returns it as [`DataRef::Int`].
///
/// # Parameters
///
/// - `value`: The raw numeric cell value (an Excel serial date/time when the
///   format is a date or time format).
/// - `format`: The cell's number format classification, if any.
/// - `is_1904`: Whether the workbook uses the 1904 date system.
///
#[inline]
pub fn format_excel_i64_ref(
    value: i64,
    format: Option<&CellFormat>,
    is_1904: bool,
) -> DataRef<'static> {
    match format {
        Some(CellFormat::DateTime | CellFormat::TimeDelta) => {
            format_excel_f64_ref(value as f64, format, is_1904)
        }
        _ => DataRef::Int(value),
    }
}

/// Convert an `i64` cell value to a date/time [`DataRef`] if the cell format
/// is a date or time format. Otherwise return it as [`DataRef::Int`].
///
/// # Parameters
///
/// - `value`: The raw numeric cell value (an Excel serial date/time when the
///   format is a date or time format).
/// - `format`: The cell's number format classification, if any.
/// - `is_1904`: Whether the workbook uses the 1904 date system.
///
pub fn format_excel_i64(value: i64, format: Option<&CellFormat>, is_1904: bool) -> Data {
    format_excel_i64_ref(value, format, is_1904).into()
}

/// Convert an `f64` cell value to a date/time [`DataRef`] if the cell format
/// is a date or time format. Otherwise return it as [`DataRef::Float`].
///
/// # Parameters
///
/// - `value`: The raw numeric cell value (an Excel serial date/time when the
///   format is a date or time format).
/// - `format`: The cell's number format classification, if any.
/// - `is_1904`: Whether the workbook uses the 1904 date system.
///
#[inline]
pub fn format_excel_f64_ref(
    value: f64,
    format: Option<&CellFormat>,
    is_1904: bool,
) -> DataRef<'static> {
    match format {
        Some(CellFormat::DateTime) => DataRef::DateTime(ExcelDateTime::new(
            value,
            ExcelDateTimeType::DateTime,
            is_1904,
        )),
        Some(CellFormat::TimeDelta) => DataRef::DateTime(ExcelDateTime::new(
            value,
            ExcelDateTimeType::TimeDelta,
            is_1904,
        )),
        _ => DataRef::Float(value),
    }
}

/// Convert an `f64` cell value to a date/time [`Data`] if the cell format is
/// a date or time format. Otherwise return it as [`Data::Float`].
///
/// # Parameters
///
/// - `value`: The raw numeric cell value (an Excel serial date/time when the
///   format is a date or time format).
/// - `format`: The cell's number format classification, if any.
/// - `is_1904`: Whether the workbook uses the 1904 date system.
pub fn format_excel_f64(value: f64, format: Option<&CellFormat>, is_1904: bool) -> Data {
    format_excel_f64_ref(value, format, is_1904).into()
}

#[test]
fn test_is_date_format() {
    let test_data = [
        //
        // DateTime.
        //
        ("ha/p\\\\m", CellFormat::DateTime),
        ("DD/MM/YY", CellFormat::DateTime),
        ("H:MM:SS;@", CellFormat::DateTime),
        ("m\"M\"d\"D\";@", CellFormat::DateTime),
        (
            "[$-404]e\"\\xfc\"m\"\\xfc\"d\"\\xfc\"",
            CellFormat::DateTime,
        ),
        // A real date token after the single fill char is still detected.
        ("*-yyyy-mm-dd", CellFormat::DateTime),
        // Inside quotes `_`, `\` and `*` are literal text, so they don't consume
        // the closing quote.
        ("\"*\"yyyy\\-mm\\-dd", CellFormat::DateTime),
        ("\"C:\\\"yyyy\\-mm\\-dd", CellFormat::DateTime),
        // `aaa` and `aaaa` are the day of the week.
        ("aaa", CellFormat::DateTime),
        ("AAAA", CellFormat::DateTime),
        ("\\(aaa\\)", CellFormat::DateTime),
        ("aaaa\\ h:mm", CellFormat::DateTime),
        // `bb` and `bbbb` are the Buddhist era year.
        ("bb", CellFormat::DateTime),
        ("bbbb", CellFormat::DateTime),
        ("BBBB", CellFormat::DateTime),
        ("\"Year \"bbbb", CellFormat::DateTime),
        // `e` is the era year and `g` the era name.
        ("e", CellFormat::DateTime),
        ("E", CellFormat::DateTime),
        ("g", CellFormat::DateTime),
        ("ee", CellFormat::DateTime),
        ("ggg", CellFormat::DateTime),
        ("e\\+", CellFormat::DateTime),
        ("[$-404]e", CellFormat::DateTime),
        ("[$-411]ggge", CellFormat::DateTime),
        //
        // TimeDelta.
        //
        ("[h]", CellFormat::TimeDelta),
        ("[m]", CellFormat::TimeDelta),
        ("[ss]", CellFormat::TimeDelta),
        ("[mm]", CellFormat::TimeDelta),
        ("[s].000", CellFormat::TimeDelta),
        ("[h]:mm:ss", CellFormat::TimeDelta),
        ("[h]:mm;[=0]\\-", CellFormat::TimeDelta),
        ("[>=100][Magenta][s].00", CellFormat::TimeDelta),
        (
            "[Blue]\\+[h]:mm;[Red]\\-[h]:mm;[Green][h]:mm",
            CellFormat::TimeDelta,
        ),
        //
        // Other.
        //
        ("\\Y000000", CellFormat::Other),
        ("0_ ;[Red]\\-0\\ ", CellFormat::Other),
        ("#,##0.0####\" YMD\"", CellFormat::Other),
        ("[>=100][Magenta].00", CellFormat::Other),
        ("#,##0\\ [$\\u20bd-46D]", CellFormat::Other),
        ("#,##0\\ [$''u20bd-46D]", CellFormat::Other),
        ("[>=100][Magenta]General", CellFormat::Other),
        ("\"$\"#,##0_);[Red](\"$\"#,##0)", CellFormat::Other),
        (
            "\"Y: \"0.00\"m\";\"Y: \"-0.00\"m\";\"Y: <num>m\";@",
            CellFormat::Other,
        ),
        (
            "#,##0.00\\ _M\"H\"_);[Red]#,##0.00\\ _M\"S\"_)",
            CellFormat::Other,
        ),
        // The `*` fill operator repeats the next character to fill the cell, so
        // that character is a literal and must not be read as a date token even
        // when it happens to be one (here `y`, `d`, `m`).
        ("0\"x\"*d", CellFormat::Other),
        ("#,##0*y", CellFormat::Other),
        ("*-#,##0", CellFormat::Other),
        // Inside quotes `_`, `\` and `*` are literal text, so they don't consume
        // the closing quote.
        ("0.0\"*\"\" ms\"", CellFormat::Other),
        ("\"SKU_\"000\" pcs\"", CellFormat::Other),
        // A single `a` that doesn't start `AM/PM` or `A/P` is literal text.
        ("\\a\\a", CellFormat::Other),
        ("0\\ \\a", CellFormat::Other),
        ("\"aaa\"0", CellFormat::Other),
        ("[$-411]0", CellFormat::Other),
        ("0\\B", CellFormat::Other),
        ("0\"b\"", CellFormat::Other),
        ("[Blue]0", CellFormat::Other),
        // `E+` and `E-` are scientific notation and `General` is not a date.
        ("0\\e", CellFormat::Other),
        ("0\\g", CellFormat::Other),
        ("0\"e\"", CellFormat::Other),
        ("General", CellFormat::Other),
        ("0.0e+00", CellFormat::Other),
        ("##0.0E-0", CellFormat::Other),
        ("0.00E+00", CellFormat::Other),
        ("\"$\"General", CellFormat::Other),
    ];

    for (format, expected) in test_data {
        assert_eq!(
            detect_custom_number_format(format),
            expected,
            "format: {format}"
        );
    }
}
