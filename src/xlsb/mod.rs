// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

mod cells_reader;

use cells_reader::parse_dimensions;
pub use cells_reader::XlsbCellsReader;

use std::borrow::Cow;
use std::collections::HashMap;
use std::io::{BufReader, Cursor, Read, Seek};

use cfb::CompoundFile;
use log::debug;

use encoding_rs::UTF_16LE;
use quick_xml::events::Event;
use quick_xml::Reader as XmlReader;
use zip::read::{ZipArchive, ZipFile};
use zip::result::ZipError;

use crate::attrs::{decode_attr, RawAttributes};
use crate::datatype::DataRef;
use crate::formats::{
    builtin_format_by_code, builtin_format_code_by_id, detect_custom_number_format, CellFormat,
};
use crate::utils::{
    check_token_len, escape_formula_string, push_cell_ref, quote_external_sheet_name,
    quote_sheet_name, read_f64, read_i32, read_u16, read_u32, read_usize, zip_entry_by_name,
    TokenLenError, ZipPathCache, COLUMN_MASK, COL_RELATIVE, ROW_RELATIVE,
};
#[cfg(feature = "picture")]
use crate::utils::{picture_extension, zip_entry_by_index};
use crate::vba::VbaProject;
use crate::xlsx::{read_app_properties, read_core_properties, read_custom_properties};
use crate::{
    Cell, Data, Dimensions, HeaderRow, Metadata, NumberFormat, Range, Reader, ReaderRef, Sheet,
    SheetType, SheetVisible, Style, StyleRange, WorkbookProperties,
};

/// Maximum nesting depth of the subexpressions in a formula. This is the
/// maximum number of nested functions in an Excel formula.
const MAX_FORMULA_DEPTH: usize = 64;

/// An enum for XLSB specific errors.
#[derive(Debug)]
#[non_exhaustive]
pub enum XlsbError {
    /// A wrapper for a variety of [`std::io::Error`] errors such as file
    /// permissions when reading a file. This can be caused by a non-existent
    /// file or parent directory or, commonly on Windows, if the file is already
    /// open in Excel.
    Io(std::io::Error),

    /// A wrapper for a variety of [`zip::result::ZipError`] errors from
    /// [`zip::ZipArchive`]. These relate to errors arising from reading the
    /// file's zip container.
    Zip(zip::result::ZipError),

    /// A wrapper for a variety of [`quick_xml::Error`] XML parsing errors, but
    /// most commonly for missing data in the target file.
    Xml(quick_xml::Error),

    /// A wrapper for a variety of [`quick_xml::events::attributes::AttrError`]
    /// errors related to attributes in XML elements.
    XmlAttr(quick_xml::events::attributes::AttrError),

    /// A general error when reading a VBA project from the file.
    Vba(crate::vba::VbaError),

    /// Unexpected value.
    Mismatch {
        /// The expected value.
        expected: &'static str,

        /// The value found.
        found: u16,
    },

    /// File not found in the zip container.
    FileNotFound(String),

    /// Invalid formula, the stack is too short.
    StackLen,

    /// Unsupported record type.
    UnsupportedType(u16),

    /// Unsupported extended token in a formula.
    Etpg(u8),

    /// Unsupported function index in a formula.
    IfTab(usize),

    /// Unsupported error value in a formula.
    BErr(u8),

    /// Unsupported token in a formula.
    Ptg(u8),

    /// A formula's subexpressions are nested more deeply than the maximum
    /// depth.
    FormulaDepth(usize),

    /// Unrecognized cell error value.
    CellError(u8),

    /// Wide string length is longer than the buffer.
    WideStr {
        /// The wide string length.
        ws_len: usize,

        /// The buffer length.
        buf_len: usize,
    },

    /// An error where a record, value or formula token is shorter than its
    /// format requires.
    Len {
        /// The number of bytes needed.
        expected: usize,

        /// The number of bytes available.
        found: usize,

        /// The name of the record, value or token, such as `PtgRefN`.
        typ: &'static str,
    },

    /// Unrecognized value for a data type.
    Unrecognized {
        /// The data type.
        typ: &'static str,

        /// The value found.
        val: String,
    },

    /// Workbook is password protected.
    Password,

    /// Specified worksheet was not found.
    WorksheetNotFound(String),

    /// A wrapper for a variety of [`quick_xml::encoding::EncodingError`]
    /// encoding errors.
    Encoding(quick_xml::encoding::EncodingError),

    /// File exceeds maximum cell count.
    CellLimitExceeded {
        /// Number of cells requested.
        requested: usize,

        /// Maximum allowed cells.
        max: usize,
    },
}

from_err!(std::io::Error, XlsbError, Io);
from_err!(zip::result::ZipError, XlsbError, Zip);
from_err!(quick_xml::Error, XlsbError, Xml);
from_err!(quick_xml::events::attributes::AttrError, XlsbError, XmlAttr);
from_err!(quick_xml::encoding::EncodingError, XlsbError, Encoding);
from_err!(crate::vba::VbaError, XlsbError, Vba);

impl From<crate::CellLimitExceeded> for XlsbError {
    fn from(e: crate::CellLimitExceeded) -> Self {
        XlsbError::CellLimitExceeded {
            requested: e.requested,
            max: e.max,
        }
    }
}

impl From<TokenLenError> for XlsbError {
    fn from(e: TokenLenError) -> Self {
        XlsbError::Len {
            typ: e.typ,
            expected: e.expected,
            found: e.found,
        }
    }
}

impl std::fmt::Display for XlsbError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            XlsbError::CellLimitExceeded { requested, max } => {
                write!(
                    f,
                    "Cell limit exceeded ({requested} cells requested, max {max})"
                )
            }
            XlsbError::Io(e) => write!(f, "I/O error: {e}"),
            XlsbError::Zip(e) => write!(f, "Zip error: {e}"),
            XlsbError::Xml(e) => write!(f, "Xml error: {e}"),
            XlsbError::XmlAttr(e) => write!(f, "Xml attribute error: {e}"),
            XlsbError::Vba(e) => write!(f, "Vba error: {e}"),
            XlsbError::Mismatch { expected, found } => {
                write!(f, "Expecting {expected}, got {found:X}")
            }
            XlsbError::FileNotFound(file) => write!(f, "File not found: '{file}'"),
            XlsbError::StackLen => write!(f, "Invalid stack length"),
            XlsbError::UnsupportedType(t) => write!(f, "Unsupported type {t:X}"),
            XlsbError::Etpg(t) => write!(f, "Unsupported etpg {t:X}"),
            XlsbError::IfTab(t) => write!(f, "Unsupported iftab {t:X}"),
            XlsbError::BErr(t) => write!(f, "Unsupported BErr {t:X}"),
            XlsbError::Ptg(t) => write!(f, "Unsupported Ptg {t:X}"),
            XlsbError::FormulaDepth(max) => {
                write!(f, "Formula nesting exceeds the maximum depth of {max}")
            }
            XlsbError::CellError(t) => write!(f, "Unsupported Cell Error code {t:X}"),
            XlsbError::Len {
                typ,
                expected,
                found,
            } => write!(
                f,
                "Invalid {typ} length, expected at least {expected}, found {found}",
            ),
            XlsbError::WideStr { ws_len, buf_len } => write!(
                f,
                "Wide str length exceeds buffer length ({ws_len} > {buf_len})",
            ),
            XlsbError::Unrecognized { typ, val } => {
                write!(f, "Unrecognized {typ}: {val}")
            }
            XlsbError::Password => write!(f, "Workbook is password protected"),
            XlsbError::WorksheetNotFound(name) => write!(f, "Worksheet '{name}' not found"),
            XlsbError::Encoding(e) => write!(f, "XML encoding error: {e}"),
        }
    }
}

impl std::error::Error for XlsbError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            XlsbError::Io(e) => Some(e),
            XlsbError::Zip(e) => Some(e),
            XlsbError::Xml(e) => Some(e),
            XlsbError::Vba(e) => Some(e),
            _ => None,
        }
    }
}

/// Xlsb reader options
#[derive(Debug, Default)]
#[non_exhaustive]
struct XlsbOptions {
    pub header_row: HeaderRow,
}

/// A Xlsb reader
pub struct Xlsb<RS> {
    zip: ZipArchive<RS>,
    extern_sheets: Vec<String>,
    sheets: Vec<(String, String)>,
    strings: Vec<String>,
    /// Cell (number) formats
    formats: Vec<CellFormat>,
    /// Cell styles, parallel to `formats`, indexed by the cell `iStyleRef`
    styles: Vec<Style>,
    is_1904: bool,
    metadata: Metadata,
    /// Workbook document properties, parsed lazily on first access.
    workbook_properties: Option<Box<WorkbookProperties>>,
    #[cfg(feature = "picture")]
    pictures: Option<Vec<(String, Vec<u8>)>>,
    options: XlsbOptions,
    zip_path_cache: ZipPathCache,
}

impl<RS: Read + Seek> Xlsb<RS> {
    /// MS-XLSB
    fn read_relationships(&mut self) -> Result<HashMap<String, String>, XlsbError> {
        let mut relationships = HashMap::new();
        match zip_entry_by_name(&mut self.zip, "xl/_rels/workbook.bin.rels") {
            Ok(f) => {
                let mut xml = XmlReader::from_reader(BufReader::new(f));
                let config = xml.config_mut();
                config.check_end_names = false;
                config.trim_text(false);
                config.check_comments = false;
                config.expand_empty_elements = true;
                let mut buf: Vec<u8> = Vec::with_capacity(64);

                loop {
                    match xml.read_event_into(&mut buf) {
                        Ok(Event::Start(e)) if e.local_name().as_ref() == "Relationship" => {
                            let (id, target) = get_attrs!(e, "Id" => id, "Target" => target)?;
                            if let (Some(id), Some(target)) = (id, target) {
                                relationships.insert(id.to_string(), decode_attr(target)?);
                            }
                        }
                        Ok(Event::Eof) => break,
                        Err(e) => return Err(XlsbError::Xml(e)),
                        _ => (),
                    }
                    buf.clear();
                }
            }
            Err(ZipError::FileNotFound) => (),
            Err(e) => return Err(XlsbError::Zip(e)),
        }
        Ok(relationships)
    }

    /// MS-XLSB 2.1.7.50 Styles
    fn read_styles(&mut self) -> Result<(), XlsbError> {
        let mut iter =
            match RecordIter::from_zip(&mut self.zip, "xl/styles.bin", &self.zip_path_cache) {
                Ok(iter) => iter,
                Err(_) => return Ok(()), // it is fine if path does not exists
            };
        let mut buf = Vec::with_capacity(1024);
        let mut number_formats = HashMap::new();
        let mut format_codes = HashMap::new();

        loop {
            match iter.read_type()? {
                0x0267 => {
                    // BrtBeginFmts
                    let len = iter.fill_buffer(&mut buf)?;
                    check_record_len("BrtBeginFmts record length", len, 4)?;
                    let len = read_usize(&buf);

                    for _ in 0..len {
                        let _ = iter.next_skip_blocks(0x002C, &[], &mut buf)?; // BrtFmt
                        let fmt_code = read_u16(&buf);
                        let fmt_str = wide_str(&buf[2..], &mut 0)?;
                        number_formats
                            .insert(fmt_code, detect_custom_number_format(fmt_str.as_ref()));
                        format_codes.insert(fmt_code, fmt_str.into_owned());
                    }
                }
                0x0269 => {
                    // BrtBeginCellXFs
                    let len = iter.fill_buffer(&mut buf)?;
                    check_record_len("BrtBeginCellXFs record length", len, 4)?;
                    let len = read_usize(&buf);
                    for _ in 0..len {
                        let _ = iter.next_skip_blocks(0x002F, &[], &mut buf)?; // BrtXF
                        let fmt_code = read_u16(&buf[2..4]);
                        let format_code = format_codes
                            .get(&fmt_code)
                            .cloned()
                            .or_else(|| {
                                builtin_format_code_by_id(u32::from(fmt_code)).map(str::to_string)
                            })
                            .unwrap_or_else(|| "General".to_string());
                        self.styles.push(Style::new().set_number_format(
                            NumberFormat::new(format_code).set_format_id(u32::from(fmt_code)),
                        ));
                        match builtin_format_by_code(fmt_code) {
                            CellFormat::DateTime => self.formats.push(CellFormat::DateTime),
                            CellFormat::TimeDelta => self.formats.push(CellFormat::TimeDelta),
                            CellFormat::Other => {
                                self.formats.push(
                                    number_formats
                                        .get(&fmt_code)
                                        .copied()
                                        .unwrap_or(CellFormat::Other),
                                );
                            }
                        }
                    }
                    // BrtBeginCellXFs is always present and always after BrtBeginFmts
                    break;
                }
                _ => {
                    // Consume the body of any unmatched record so that its
                    // bytes aren't read as the next record.
                    let _ = iter.fill_buffer(&mut buf)?;
                }
            }
            buf.clear();
        }

        Ok(())
    }

    /// MS-XLSB 2.1.7.45
    fn read_shared_strings(&mut self) -> Result<(), XlsbError> {
        let mut iter =
            match RecordIter::from_zip(&mut self.zip, "xl/sharedStrings.bin", &self.zip_path_cache)
            {
                Ok(iter) => iter,
                Err(_) => return Ok(()), // it is fine if path does not exists
            };
        let mut buf = Vec::with_capacity(1024);

        let len = iter.next_skip_blocks(0x009F, &[], &mut buf)?; // BrtBeginSst
        check_record_len("BrtBeginSst record length", len, 8)?;
        let len = read_usize(&buf[4..8]);

        // BrtSSTItems
        for _ in 0..len {
            let _ = iter.next_skip_blocks(
                0x0013,
                &[
                    (0x0023, Some(0x0024)), // future
                ],
                &mut buf,
            )?; // BrtSSTItem
            self.strings.push(wide_str(&buf[1..], &mut 0)?.into_owned());
        }
        Ok(())
    }

    /// Read the sheet names of the other workbooks that formulas refer to, by
    /// relationship id, from the BrtSupTabs record of each external link.
    fn read_external_sheet_names(
        &mut self,
        relationships: &HashMap<String, String>,
    ) -> HashMap<String, Vec<String>> {
        let mut external_sheet_names = HashMap::new();
        let mut buf = Vec::with_capacity(64);
        for (id, target) in relationships {
            if !target.starts_with("externalLinks/") {
                continue;
            }
            let path = format!("xl/{target}");
            let Ok(mut iter) = RecordIter::from_zip(&mut self.zip, &path, &self.zip_path_cache)
            else {
                continue;
            };
            let Ok(len) = iter.next_skip_blocks(0x0167, &[], &mut buf) else {
                continue;
            };
            let count = buf.get(..4).map_or(0, read_u32);
            let mut names = Vec::new();
            let mut pos = 4;
            for _ in 0..count {
                let mut str_len = 0;
                match buf.get(pos..len).map(|b| wide_str(b, &mut str_len)) {
                    Some(Ok(name)) => names.push(name.into_owned()),
                    _ => break,
                }
                pos += str_len;
            }
            external_sheet_names.insert(id.clone(), names);
        }
        external_sheet_names
    }

    /// MS-XLSB 2.1.7.61
    fn read_workbook(&mut self, relationships: &HashMap<String, String>) -> Result<(), XlsbError> {
        let mut external_sheet_names = self.read_external_sheet_names(relationships);
        let mut iter =
            RecordIter::from_zip(&mut self.zip, "xl/workbook.bin", &self.zip_path_cache)?;
        let mut buf = Vec::with_capacity(1024);

        loop {
            match iter.read_type()? {
                0x0099 => {
                    let len = iter.fill_buffer(&mut buf)?;
                    check_record_len("BrtWbProp record length", len, 1)?;
                    self.is_1904 = &buf[0] & 0x1 != 0;
                } // BrtWbProp
                0x009C => {
                    // BrtBundleSh
                    let len = iter.fill_buffer(&mut buf)?;
                    check_record_len("BrtBundleSh record length", len, 12)?;
                    let rel_len = read_u32(&buf[8..len]);
                    if rel_len != 0xFFFF_FFFF {
                        let rel_len = rel_len as usize * 2;
                        check_record_len("BrtBundleSh record length", len, 12 + rel_len)?;
                        let relid = &buf[12..12 + rel_len];
                        // converts utf16le to utf8 for HashMap search
                        let relid = UTF_16LE.decode_without_bom_handling(relid).0;
                        let Some(target) = relationships.get(&*relid) else {
                            return Err(XlsbError::Unrecognized {
                                typ: "sheet relationship id",
                                val: relid.to_string(),
                            });
                        };
                        let path = format!("xl/{target}");
                        // ST_SheetState
                        let visible = match read_u32(&buf) {
                            0 => SheetVisible::Visible,
                            1 => SheetVisible::Hidden,
                            2 => SheetVisible::VeryHidden,
                            v => {
                                return Err(XlsbError::Unrecognized {
                                    typ: "BoundSheet8:hsState",
                                    val: v.to_string(),
                                })
                            }
                        };
                        let typ = match path.split('/').nth(1) {
                            Some("worksheets") => SheetType::WorkSheet,
                            Some("chartsheets") => SheetType::ChartSheet,
                            Some("dialogsheets") => SheetType::DialogSheet,
                            // Excel 4.0 macro sheets and international macro sheets.
                            Some("macrosheets") => SheetType::MacroSheet,
                            _ => {
                                return Err(XlsbError::Unrecognized {
                                    typ: "BoundSheet8:dt",
                                    val: path.to_string(),
                                })
                            }
                        };
                        let name = wide_str(&buf[12 + rel_len..len], &mut 0)?;
                        self.metadata.sheets.push(Sheet {
                            name: name.to_string(),
                            typ,
                            visible,
                        });
                        self.sheets.push((name.into_owned(), path));
                    }
                }
                0x0090 => {
                    // BrtEndBundleShs: consume its (empty) body so the next read
                    // starts at the following record.
                    let _ = iter.fill_buffer(&mut buf)?;
                    break;
                }
                _ => {
                    // Consume the body of any unmatched workbook-global record
                    // to avoid reading its trailing bytes in the next read.
                    let _ = iter.fill_buffer(&mut buf)?;
                }
            }
            buf.clear();
        }

        // BrtName
        let mut defined_names = Vec::new();
        // The supporting workbooks of the external sheets: the number and sheet
        // names of another workbook or an add-in, or `None` for this workbook.
        let mut supporting_books: Vec<Option<(usize, Vec<String>)>> = Vec::new();
        let mut external_books = 0;
        loop {
            let typ = iter.read_type()?;
            match typ {
                0x0163 => {
                    // BrtSupBookSrc: another workbook, numbered from 1 as in
                    // `[1]Sheet1!A1`.
                    let len = iter.fill_buffer(&mut buf)?;
                    let names = wide_str(&buf[..len], &mut 0)
                        .ok()
                        .and_then(|id| external_sheet_names.remove(&*id))
                        .unwrap_or_default();
                    external_books += 1;
                    supporting_books.push(Some((external_books, names)));
                }
                0x0165 | 0x0166 => {
                    // BrtSupSelf and BrtSupSame: this workbook.
                    let _ = iter.fill_buffer(&mut buf)?;
                    supporting_books.push(None);
                }
                0x029B => {
                    // BrtSupAddin: an add-in, which has no sheets and no
                    // number like `[1]`, but still takes a supporting book
                    // index.
                    let _ = iter.fill_buffer(&mut buf)?;
                    supporting_books.push(Some((0, Vec::new())));
                }
                0x016A => {
                    // BrtExternSheet
                    let len = iter.fill_buffer(&mut buf)?;
                    check_record_len("BrtExternSheet record length", len, 4)?;
                    let cxti = read_u32(&buf[..4]) as usize;
                    if cxti < 1_000_000 {
                        self.extern_sheets.reserve(cxti);
                    }
                    let sheets = &self.sheets;
                    let supporting_books = &supporting_books;
                    let extern_sheets = buf[4..len]
                        .as_chunks::<12>()
                        .0
                        .iter()
                        .map(|xti| {
                            let book = supporting_books.get(read_u32(&xti[..4]) as usize);
                            match (read_i32(&xti[4..8]), book) {
                                (-2, _) => "#ThisWorkbook".to_string(),
                                (-1, _) => "#InvalidWorkSheet".to_string(),
                                (p, Some(Some((n, names)))) => usize::try_from(p)
                                    .ok()
                                    .and_then(|p| names.get(p))
                                    .map_or_else(
                                        || "#Unknown".to_string(),
                                        |name| quote_external_sheet_name(*n, name),
                                    ),
                                (p, _) if p >= 0 && (p as usize) < sheets.len() => {
                                    quote_sheet_name(&sheets[p as usize].0).into_owned()
                                }
                                _ => "#Unknown".to_string(),
                            }
                        })
                        .take(cxti)
                        .collect();
                    self.extern_sheets = extern_sheets;
                }
                0x0027 => {
                    // BrtName
                    let len = iter.fill_buffer(&mut buf)?;
                    let record = &buf[..len];
                    let truncated = || XlsbError::Unrecognized {
                        typ: "BrtName record length",
                        val: len.to_string(),
                    };
                    let mut str_len = 0;
                    let name = wide_str(record.get(9..).ok_or_else(truncated)?, &mut str_len)?
                        .into_owned();
                    let rgce_start = 13 + str_len;
                    let rgce_len =
                        read_u32(record.get(9 + str_len..rgce_start).ok_or_else(truncated)?)
                            as usize;
                    let rgce_end = rgce_start.checked_add(rgce_len).ok_or_else(truncated)?;
                    let rgce = record.get(rgce_start..rgce_end).ok_or_else(truncated)?;
                    let formula = parse_formula(rgce, &self.extern_sheets, &defined_names, (0, 0))?;
                    defined_names.push((name, formula));
                }
                0x009D | 0x0225 | 0x018D | 0x0180 | 0x009A | 0x0252 | 0x0229 | 0x009B | 0x0084 => {
                    // record supposed to happen AFTER BrtNames
                    self.metadata.names = defined_names;
                    return Ok(());
                }
                _ => {
                    debug!("Unsupported type {typ:X}");
                    // Consume the body so its bytes aren't read as the next record.
                    let _ = iter.fill_buffer(&mut buf)?;
                }
            }
        }
    }

    /// Check if the workbook uses the 1904 date system.
    ///
    /// Returns `true` if the workbook uses the 1904 date epoch (used by some older
    /// Mac versions of Excel), or `false` if it uses the standard 1900 date epoch.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Error, Xlsb};
    ///
    /// fn main() -> Result<(), Error> {
    ///     let workbook: Xlsb<_> = open_workbook("tests/date_1904.xlsb")?;
    ///     let is_1904 = workbook.has_1904_epoch();
    ///     println!("Uses 1904 date system: {}", is_1904);
    ///     Ok(())
    /// }
    /// ```
    pub fn has_1904_epoch(&self) -> bool {
        self.is_1904
    }

    /// Get a cells reader for a given worksheet
    pub fn worksheet_cells_reader<'a>(
        &'a mut self,
        name: &str,
    ) -> Result<XlsbCellsReader<'a, RS>, XlsbError> {
        let path = match self.sheets.iter().find(|&(n, _)| n == name) {
            Some((_, path)) => path.clone(),
            None => return Err(XlsbError::WorksheetNotFound(name.into())),
        };
        let iter = RecordIter::from_zip(&mut self.zip, &path, &self.zip_path_cache)?;
        XlsbCellsReader::new(
            iter,
            &self.formats,
            &self.strings,
            &self.extern_sheets,
            &self.metadata.names,
            self.is_1904,
        )
    }

    /// Get the cell styles of a worksheet.
    ///
    /// Returns a [`StyleRange`] with the number format of each cell that has
    /// a non-default format, in the same form as
    /// [`Xlsx::worksheet_style()`](crate::Xlsx::worksheet_style). Only the
    /// number formats are read from xlsb files: the fonts, fills, borders,
    /// alignment and protection of the styles are `None`.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Reader, Xlsb};
    ///
    /// # let path = format!("{}/tests/number_formats.xlsb", env!("CARGO_MANIFEST_DIR"));
    /// let mut workbook: Xlsb<_> = open_workbook(path).unwrap();
    /// let styles = workbook.worksheet_style("Sheet1").unwrap();
    ///
    /// if let Some(number_format) = styles.get((1, 1)).and_then(|s| s.number_format.as_ref()) {
    ///     println!("B2 format: {}", number_format.format_code);
    /// }
    /// ```
    pub fn worksheet_style(&mut self, name: &str) -> Result<StyleRange, XlsbError> {
        let mut cell_reader = self.worksheet_cells_reader(name)?;
        let mut cells = Vec::new();
        while let Some(cell) = cell_reader.next_style_id()? {
            cells.push(cell);
        }
        drop(cell_reader);
        Ok(StyleRange::from_style_ids(cells, self.styles.clone()))
    }

    /// Get the workbook document properties.
    ///
    /// Read the document properties, such as the creator, title, application
    /// and company, and any custom document properties, into a
    /// [`WorkbookProperties`] struct. Missing fields are returned as `None`.
    ///
    /// See [`Xlsx::workbook_properties()`](crate::Xlsx::workbook_properties)
    /// for an example.
    ///
    pub fn workbook_properties(&mut self) -> Result<WorkbookProperties, XlsbError> {
        if self.workbook_properties.is_none() {
            let mut props = WorkbookProperties::default();
            read_core_properties(&mut self.zip, &mut props, &self.zip_path_cache)
                .map_err(xlsx_error_to_xlsb)?;
            read_app_properties(&mut self.zip, &mut props, &self.zip_path_cache)
                .map_err(xlsx_error_to_xlsb)?;
            read_custom_properties(&mut self.zip, &mut props, &self.zip_path_cache)
                .map_err(xlsx_error_to_xlsb)?;
            self.workbook_properties = Some(Box::new(props));
        }
        Ok(self
            .workbook_properties
            .as_deref()
            .cloned()
            .expect("workbook properties are initialized above"))
    }

    /// Get the merged cells/regions in a worksheet by sheet name.
    ///
    /// Merged cells in Excel are a range of cells that have been merged to act
    /// as a single cell. It is often used to create headers or titles that span
    /// multiple columns or rows.
    ///
    /// The function returns a vector of [`Dimensions`] for the merged cells in
    /// the named worksheet.
    ///
    /// # Parameters
    ///
    /// - `name`: The name of the worksheet.
    ///
    /// # Errors
    ///
    /// - [`XlsbError::WorksheetNotFound`] if no worksheet with the given name
    ///   exists.
    /// - [`XlsbError::Unrecognized`] if a merged cell record is malformed.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Error, Reader, Xlsb};
    ///
    /// fn main() -> Result<(), Error> {
    ///     let path = "tests/merge_cells.xlsb";
    ///
    ///     // Open the workbook.
    ///     let mut workbook: Xlsb<_> = open_workbook(path)?;
    ///
    ///     // Get the names of all the sheets in the workbook.
    ///     let sheet_names = workbook.sheet_names();
    ///
    ///     for sheet_name in &sheet_names {
    ///         println!("{sheet_name}:");
    ///
    ///         // Get the merged cells in the current sheet.
    ///         let merge_cells = workbook.merge_cells_by_sheet_name(sheet_name)?;
    ///
    ///         // Print the dimensions of each merged region.
    ///         for dimension in &merge_cells {
    ///             println!("    {dimension:?}");
    ///         }
    ///     }
    ///
    ///     Ok(())
    /// }
    /// ```
    ///
    /// Output:
    ///
    /// ```text
    /// Sheet1:
    ///     Dimensions { start: (0, 0), end: (0, 1) }
    ///     Dimensions { start: (1, 0), end: (3, 0) }
    ///     Dimensions { start: (1, 1), end: (3, 3) }
    /// ```
    ///
    pub fn merge_cells_by_sheet_name(&mut self, name: &str) -> Result<Vec<Dimensions>, XlsbError> {
        let path = match self.sheets.iter().find(|&(n, _)| n == name) {
            Some((_, path)) => path.clone(),
            None => return Err(XlsbError::WorksheetNotFound(name.into())),
        };
        let mut iter = RecordIter::from_zip(&mut self.zip, &path, &self.zip_path_cache)?;
        let mut buf = Vec::with_capacity(64);
        let mut merge_cells = Vec::new();

        // MS-XLSB 2.1.7.62 Worksheet: the MERGECELLS block follows the sheet data.
        loop {
            let typ = iter.read_type()?;
            let len = iter.fill_buffer(&mut buf)?;
            match typ {
                // BrtMergeCell
                0x00B0 => {
                    if len < 16 {
                        return Err(XlsbError::Unrecognized {
                            typ: "BrtMergeCell record length",
                            val: len.to_string(),
                        });
                    }
                    merge_cells.push(parse_dimensions(&buf[..16]));
                }
                // BrtEndMergeCells | BrtEndSheet
                0x00B2 | 0x0082 => break,
                _ => {}
            }
        }

        Ok(merge_cells)
    }

    /// Get the merged cells/regions in a worksheet by sheet index.
    ///
    /// Merged cells in Excel are a range of cells that have been merged to act
    /// as a single cell. It is often used to create headers or titles that span
    /// multiple columns or rows.
    ///
    /// The function returns a vector of [`Dimensions`] for the merged cells in
    /// the worksheet at the given index.
    ///
    /// # Parameters
    ///
    /// - `id`: The zero-based index of the worksheet.
    ///
    /// # Errors
    ///
    /// - [`XlsbError::WorksheetNotFound`] if `id` is out of range.
    /// - [`XlsbError::Unrecognized`] if a merged cell record is malformed.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Error, Xlsb};
    ///
    /// fn main() -> Result<(), Error> {
    ///     let path = "tests/merge_cells.xlsb";
    ///
    ///     // Open the workbook.
    ///     let mut workbook: Xlsb<_> = open_workbook(path)?;
    ///
    ///     // Get the merged cells in the first worksheet.
    ///     let merge_cells = workbook.merge_cells_by_sheet_id(0)?;
    ///
    ///     // Print the dimensions of each merged region.
    ///     for dimension in &merge_cells {
    ///         println!("{dimension:?}");
    ///     }
    ///
    ///     Ok(())
    /// }
    /// ```
    ///
    /// Output:
    ///
    /// ```text
    /// Dimensions { start: (0, 0), end: (0, 1) }
    /// Dimensions { start: (1, 0), end: (3, 0) }
    /// Dimensions { start: (1, 1), end: (3, 3) }
    /// ```
    ///
    pub fn merge_cells_by_sheet_id(&mut self, id: usize) -> Result<Vec<Dimensions>, XlsbError> {
        let name = self
            .metadata()
            .sheets
            .get(id)
            .map(|sheet| sheet.name.clone())
            .ok_or_else(|| {
                XlsbError::WorksheetNotFound(format!("Sheet index {id} out of range"))
            })?;

        self.merge_cells_by_sheet_name(&name)
    }

    #[cfg(feature = "picture")]
    fn read_pictures(&mut self) -> Result<(), XlsbError> {
        let mut pics = Vec::new();
        for i in 0..self.zip.len() {
            let mut zfile = zip_entry_by_index(&mut self.zip, i)?;
            let Some(ext) = picture_extension(zfile.name_raw(), b"xl/media") else {
                continue;
            };
            let mut buf: Vec<u8> = Vec::new();
            zfile.read_to_end(&mut buf)?;
            pics.push((ext.to_string(), buf));
        }
        if !pics.is_empty() {
            self.pictures = Some(pics);
        }
        Ok(())
    }
}

impl<RS: Read + Seek> Reader<RS> for Xlsb<RS> {
    type Error = XlsbError;

    fn new(mut reader: RS) -> Result<Self, XlsbError> {
        check_for_password_protected(&mut reader)?;

        let zip = ZipArchive::new(reader)?;
        let zip_path_cache = ZipPathCache::new(&zip);
        let mut xlsb = Xlsb {
            zip,
            sheets: Vec::new(),
            strings: Vec::new(),
            extern_sheets: Vec::new(),
            formats: Vec::new(),
            styles: Vec::new(),
            is_1904: false,
            metadata: Metadata::default(),
            workbook_properties: None,
            #[cfg(feature = "picture")]
            pictures: None,
            options: XlsbOptions::default(),
            zip_path_cache,
        };
        xlsb.read_shared_strings()?;
        xlsb.read_styles()?;
        let relationships = xlsb.read_relationships()?;
        xlsb.read_workbook(&relationships)?;
        #[cfg(feature = "picture")]
        xlsb.read_pictures()?;

        Ok(xlsb)
    }

    fn with_header_row(&mut self, header_row: HeaderRow) -> &mut Self {
        self.options.header_row = header_row;
        self
    }

    fn vba_project(&mut self) -> Result<Option<VbaProject>, XlsbError> {
        let mut f = match zip_entry_by_name(&mut self.zip, "xl/vbaProject.bin") {
            Ok(f) => f,
            Err(ZipError::FileNotFound) => return Ok(None),
            Err(e) => return Err(e.into()),
        };

        let mut buf = Vec::new();
        f.read_to_end(&mut buf)?;

        // Wrap the buffer in a Cursor to supply the Seek bound that
        // `VbaProject::new()` requires of the cfb crate.
        let mut cursor = Cursor::new(buf);
        let vba = VbaProject::new(&mut cursor)?;
        Ok(Some(vba))
    }

    fn metadata(&self) -> &Metadata {
        &self.metadata
    }

    /// MS-XLSB 2.1.7.62
    fn worksheet_range(&mut self, name: &str) -> Result<Range<Data>, XlsbError> {
        let rge = self.worksheet_range_ref(name)?;
        let inner = rge.inner.into_iter().map(|v| v.into()).collect();
        Ok(Range {
            start: rge.start,
            end: rge.end,
            inner,
        })
    }

    /// MS-XLSB 2.1.7.62
    fn worksheet_formula(&mut self, name: &str) -> Result<Range<String>, XlsbError> {
        let mut cells_reader = self.worksheet_cells_reader(name)?;
        // Read the formulas with `formulas()` rather than a `next_formula()`
        // loop, since it resolves the shared formula cells.
        let cells = cells_reader.formulas()?;
        Ok(Range::from_sparse(cells)?)
    }

    fn worksheet_style(&mut self, name: &str) -> Result<StyleRange, XlsbError> {
        Xlsb::worksheet_style(self, name)
    }

    /// MS-XLSB 2.1.7.62
    fn worksheets(&mut self) -> Vec<(String, Range<Data>)> {
        let sheets = self
            .sheets
            .iter()
            .map(|(name, _)| name.clone())
            .collect::<Vec<_>>();
        sheets
            .into_iter()
            .filter_map(|name| {
                let ws = self.worksheet_range(&name).ok()?;
                Some((name, ws))
            })
            .collect()
    }

    #[cfg(feature = "picture")]
    fn pictures(&self) -> Option<Vec<(String, Vec<u8>)>> {
        self.pictures.to_owned()
    }
}

impl<RS: Read + Seek> ReaderRef<RS> for Xlsb<RS> {
    fn worksheet_range_ref<'a>(&'a mut self, name: &str) -> Result<Range<DataRef<'a>>, XlsbError> {
        let header_row = self.options.header_row;
        let mut cell_reader = self.worksheet_cells_reader(name)?;
        let len = cell_reader.dimensions().len();
        let mut cells = Vec::new();
        if len < 100_000 {
            cells.reserve(len as usize);
        }

        match header_row {
            HeaderRow::FirstNonEmptyRow => {
                // the header row is the row of the first non-empty cell
                loop {
                    match cell_reader.next_cell() {
                        Ok(Some(Cell {
                            val: DataRef::Empty,
                            ..
                        })) => (),
                        Ok(Some(cell)) => cells.push(cell),
                        Ok(None) => break,
                        Err(e) => return Err(e),
                    }
                }
            }
            HeaderRow::Row(header_row_idx) => {
                // If `header_row` is a row index, we only add non-empty cells after this index.
                loop {
                    match cell_reader.next_cell() {
                        Ok(Some(Cell {
                            val: DataRef::Empty,
                            ..
                        })) => (),
                        Ok(Some(cell)) => {
                            if cell.pos.0 >= header_row_idx {
                                cells.push(cell);
                            }
                        }
                        Ok(None) => break,
                        Err(e) => return Err(e),
                    }
                }

                // If `header_row` is set and the first non-empty cell is not at the `header_row`, we add
                // an empty cell at the beginning with row `header_row` and same column as the first non-empty cell.
                if cells.first().is_some_and(|c| c.pos.0 != header_row_idx) {
                    cells.insert(
                        0,
                        Cell {
                            pos: (
                                header_row_idx,
                                cells.first().expect("cells should not be empty").pos.1,
                            ),
                            val: DataRef::Empty,
                        },
                    );
                }
            }
        }

        Ok(Range::from_sparse(cells)?)
    }
}

pub(crate) struct RecordIter<'a, RS>
where
    RS: Read + Seek,
{
    b: [u8; 1],
    r: BufReader<ZipFile<'a, RS>>,
}

impl<'a, RS> RecordIter<'a, RS>
where
    RS: Read + Seek,
{
    fn from_zip(
        zip: &'a mut ZipArchive<RS>,
        path: &str,
        cache: &ZipPathCache,
    ) -> Result<RecordIter<'a, RS>, XlsbError> {
        match cache.by_path(zip, path) {
            Some(Ok(f)) => Ok(RecordIter {
                r: BufReader::new(f),
                b: [0],
            }),
            Some(Err(e)) => Err(XlsbError::Zip(e)),
            None => Err(XlsbError::FileNotFound(path.into())),
        }
    }

    fn read_u8(&mut self) -> Result<u8, std::io::Error> {
        self.r.read_exact(&mut self.b)?;
        Ok(self.b[0])
    }

    /// Read next type, until we have no future record
    fn read_type(&mut self) -> Result<u16, std::io::Error> {
        let b = self.read_u8()?;
        let typ = if (b & 0x80) == 0x80 {
            (b & 0x7F) as u16 + (((self.read_u8()? & 0x7F) as u16) << 7)
        } else {
            b as u16
        };
        Ok(typ)
    }

    fn fill_buffer(&mut self, buf: &mut Vec<u8>) -> Result<usize, std::io::Error> {
        let mut b = self.read_u8()?;
        let mut len = (b & 0x7F) as usize;
        for i in 1..4 {
            if (b & 0x80) == 0 {
                break;
            }
            b = self.read_u8()?;
            len += ((b & 0x7F) as usize) << (7 * i);
        }
        if buf.len() < len {
            buf.resize(len, 0);
        }

        self.r.read_exact(&mut buf[..len])?;
        Ok(len)
    }

    /// Reads next type, and discard blocks between `start` and `end`
    fn next_skip_blocks(
        &mut self,
        record_type: u16,
        bounds: &[(u16, Option<u16>)],
        buf: &mut Vec<u8>,
    ) -> Result<usize, XlsbError> {
        loop {
            let typ = self.read_type()?;
            let len = self.fill_buffer(buf)?;
            if typ == record_type {
                return Ok(len);
            }
            if let Some(end) = bounds.iter().find(|b| b.0 == typ).and_then(|b| b.1) {
                while self.read_type()? != end {
                    let _ = self.fill_buffer(buf)?;
                }
                let _ = self.fill_buffer(buf)?;
            }
        }
    }
}

/// Returns an error if a record of `len` bytes is shorter than `min` bytes.
fn check_record_len(typ: &'static str, len: usize, min: usize) -> Result<(), XlsbError> {
    if len < min {
        return Err(XlsbError::Unrecognized {
            typ,
            val: len.to_string(),
        });
    }
    Ok(())
}

fn wide_str<'a>(buf: &'a [u8], str_len: &mut usize) -> Result<Cow<'a, str>, XlsbError> {
    if buf.len() < 4 {
        return Err(XlsbError::WideStr {
            ws_len: 4,
            buf_len: buf.len(),
        });
    }
    let len = read_u32(buf) as usize;
    if buf.len() < 4 + len * 2 {
        return Err(XlsbError::WideStr {
            ws_len: 4 + len * 2,
            buf_len: buf.len(),
        });
    }
    *str_len = 4 + len * 2;
    let s = &buf[4..*str_len];
    Ok(UTF_16LE.decode_without_bom_handling(s).0)
}

/// A zero-based row and a column field in the form `push_cell_ref()` takes.
type CellRef = (u32, u16);

/// Read a `PtgRefN` operand, a cell reference whose relative parts are
/// offsets from `anchor`.
///
/// Returns the zero-based row and a column field in the form `push_cell_ref()`
/// takes. The column is absolute and the token's relative flags are kept. A
/// relative row is a signed 32-bit offset and a relative column a signed 14-bit
/// offset. Both wrap around at the edge of the sheet.
fn read_ref_n(rgce: &[u8], anchor: (u32, u32)) -> Result<CellRef, XlsbError> {
    if rgce.len() < 6 {
        return Err(XlsbError::Len {
            typ: "PtgRefN",
            expected: 6,
            found: rgce.len(),
        });
    }
    let raw_row = read_u32(rgce);
    let col_field = read_u16(&rgce[4..6]);
    let flags = col_field & (ROW_RELATIVE | COL_RELATIVE);

    let row = if flags & ROW_RELATIVE != 0 {
        anchor.0.wrapping_add(raw_row)
    } else {
        raw_row
    };

    let col = if flags & COL_RELATIVE != 0 {
        // Sign-extend the 14-bit delta before applying it.
        let delta = ((col_field << 2) as i16 >> 2) as i32;
        (anchor.1 as i32).wrapping_add(delta) as u32
    } else {
        u32::from(col_field & COLUMN_MASK)
    };

    Ok((row & 0xF_FFFF, (col as u16 & COLUMN_MASK) | flags))
}

/// Read a `PtgAreaN` operand as its two corners, each in the form
/// `read_ref_n()` returns.
fn read_area_n(rgce: &[u8], anchor: (u32, u32)) -> Result<(CellRef, CellRef), XlsbError> {
    if rgce.len() < 12 {
        return Err(XlsbError::Len {
            typ: "PtgAreaN",
            expected: 12,
            found: rgce.len(),
        });
    }

    // The operand is stored as rwFirst(4) rwLast(4) colFirst(2) colLast(2).
    // Repack each corner into the row and column layout of a PtgRefN.
    let first = [rgce[0], rgce[1], rgce[2], rgce[3], rgce[8], rgce[9]];
    let second = [rgce[4], rgce[5], rgce[6], rgce[7], rgce[10], rgce[11]];
    Ok((read_ref_n(&first, anchor)?, read_ref_n(&second, anchor)?))
}

/// The sheet name that the `ixti` of a 3D reference token points at.
fn extern_sheet(sheets: &[String], ixti: u16) -> Result<&str, XlsbError> {
    sheets
        .get(ixti as usize)
        .map(String::as_str)
        .ok_or_else(|| XlsbError::Unrecognized {
            typ: "extern sheet index",
            val: ixti.to_string(),
        })
}

/// The row a `PtgExp` token points at, if `rgce` is a shared formula cell.
///
/// A shared formula cell carries a single `PtgExp` token naming the first row
/// of the shared formula's range. The actual token stream lives in a separate
/// `BrtShrFmla` or `BrtArrFmla` record.
pub(crate) fn shared_formula_anchor_row(rgce: &[u8]) -> Option<u32> {
    (rgce.len() >= 5 && rgce[0] == 0x01).then(|| read_u32(&rgce[1..5]))
}

/// Formula parsing
///
/// [MS-XLSB 2.2.2]
/// [MS-XLSB 2.5.97]
///
/// See Ptg [2.5.97.16]
///
/// The `anchor` is the cell the formula belongs to, as a zero-based `(row,
/// col)`. It is required because the `N`-class reference tokens like `PtgRefN`
/// and `PtgAreaN`, which are the ones shared and array formulas are built from,
/// store offsets from the cell being evaluated rather than absolute positions.
fn parse_formula(
    rgce: &[u8],
    sheets: &[String],
    names: &[(String, String)],
    anchor: (u32, u32),
) -> Result<String, XlsbError> {
    parse_formula_at_depth(rgce, sheets, names, anchor, 0)
}

/// Parse a formula, or a subexpression of a formula at a nesting `depth`. See
/// [`parse_formula()`].
fn parse_formula_at_depth(
    mut rgce: &[u8],
    sheets: &[String],
    names: &[(String, String)],
    anchor: (u32, u32),
    depth: usize,
) -> Result<String, XlsbError> {
    if rgce.is_empty() {
        return Ok(String::new());
    }

    let mut stack = Vec::new();
    let mut formula = String::with_capacity(rgce.len());
    while !rgce.is_empty() {
        let ptg = rgce[0];
        rgce = &rgce[1..];
        match ptg {
            0x3a | 0x5a | 0x7a => {
                // PtgRef3d
                check_token_len("PtgRef3d", rgce, 8)?;
                let ixti = read_u16(&rgce[0..2]);
                stack.push(formula.len());
                formula.push_str(extern_sheet(sheets, ixti)?);
                formula.push('!');
                push_cell_ref(read_u32(&rgce[2..6]), read_u16(&rgce[6..8]), &mut formula);
                rgce = &rgce[8..];
            }
            0x3b | 0x5b | 0x7b => {
                // PtgArea3d
                check_token_len("PtgArea3d", rgce, 14)?;
                let ixti = read_u16(&rgce[0..2]);
                stack.push(formula.len());
                formula.push_str(extern_sheet(sheets, ixti)?);
                formula.push('!');
                push_cell_ref(read_u32(&rgce[2..6]), read_u16(&rgce[10..12]), &mut formula);
                formula.push(':');
                push_cell_ref(
                    read_u32(&rgce[6..10]),
                    read_u16(&rgce[12..14]),
                    &mut formula,
                );
                rgce = &rgce[14..];
            }
            0x3c | 0x5c | 0x7c => {
                // PtgRefErr3d
                check_token_len("PtgRefErr3d", rgce, 8)?;
                let ixti = read_u16(&rgce[0..2]);
                stack.push(formula.len());
                formula.push_str(extern_sheet(sheets, ixti)?);
                formula.push('!');
                formula.push_str("#REF!");
                rgce = &rgce[8..];
            }
            0x3d | 0x5d | 0x7d => {
                // PtgAreaErr3d
                check_token_len("PtgAreaErr3d", rgce, 14)?;
                let ixti = read_u16(&rgce[0..2]);
                stack.push(formula.len());
                formula.push_str(extern_sheet(sheets, ixti)?);
                formula.push('!');
                formula.push_str("#REF!");
                rgce = &rgce[14..];
            }
            0x01 => {
                // PtgExp: a lone PtgExp is resolved earlier from its shared or
                // array formula, so one found here is unexpected and is skipped.
                debug!("ignoring PtgExp that isn't a cell's only token");
                stack.push(formula.len());
                // The operand is the first row of the shared formula's range.
                check_token_len("PtgExp", rgce, 4)?;
                rgce = &rgce[4..];
            }
            0x03..=0x11 => {
                // binary operation
                let e2 = stack.pop().ok_or(XlsbError::StackLen)?;
                let e2 = formula.split_off(e2);
                // imaginary 'e1' will actually already be the start of the binary op
                let op = match ptg {
                    0x03 => "+",
                    0x04 => "-",
                    0x05 => "*",
                    0x06 => "/",
                    0x07 => "^",
                    0x08 => "&",
                    0x09 => "<",
                    0x0A => "<=",
                    0x0B => "=",
                    0x0C => ">=",
                    0x0D => ">",
                    0x0E => "<>",
                    0x0F => " ",
                    0x10 => ",",
                    0x11 => ":",
                    _ => unreachable!(),
                };
                formula.push_str(op);
                formula.push_str(&e2);
            }
            0x12 => {
                let e = stack.last().ok_or(XlsbError::StackLen)?;
                formula.insert(*e, '+');
            }
            0x13 => {
                let e = stack.last().ok_or(XlsbError::StackLen)?;
                formula.insert(*e, '-');
            }
            0x14 => {
                formula.push('%');
            }
            0x15 => {
                let e = stack.last().ok_or(XlsbError::StackLen)?;
                formula.insert(*e, '(');
                formula.push(')');
            }
            0x16 => {
                stack.push(formula.len());
            }
            0x17 => {
                stack.push(formula.len());
                formula.push('\"');
                check_token_len("PtgStr", rgce, 2)?;
                let cch = read_u16(&rgce[0..2]) as usize;
                check_token_len("PtgStr", rgce, 2 + 2 * cch)?;
                let start = formula.len();
                formula.push_str(
                    &UTF_16LE
                        .decode_without_bom_handling(&rgce[2..2 + 2 * cch])
                        .0,
                );
                escape_formula_string(&mut formula, start);
                formula.push('\"');
                rgce = &rgce[2 + 2 * cch..];
            }
            0x18 => {
                stack.push(formula.len());
                check_token_len("PtgExtraLong", rgce, 1)?;
                let eptg = rgce[0];
                rgce = &rgce[1..];
                match eptg {
                    0x19 => {
                        check_token_len("PtgList", rgce, 12)?;
                        rgce = &rgce[12..];
                    }
                    0x1D => {
                        check_token_len("PtgSxName", rgce, 4)?;
                        rgce = &rgce[4..];
                    }
                    e => return Err(XlsbError::Etpg(e)),
                }
            }
            0x19 => {
                check_token_len("PtgAttr", rgce, 1)?;
                let eptg = rgce[0];
                rgce = &rgce[1..];
                match eptg {
                    0x01 | 0x02 | 0x08 | 0x20 | 0x21 | 0x40 | 0x41 | 0x80 => {
                        check_token_len("PtgAttr", rgce, 2)?;
                        rgce = &rgce[2..];
                    }
                    0x04 => {
                        check_token_len("PtgAttrChoose", rgce, 2)?;
                        let n = read_u16(&rgce[..2]) as usize + 1;
                        check_token_len("PtgAttrChoose", &rgce[2..], 2 * n)?;
                        rgce = &rgce[2 + 2 * n..];
                    }
                    0x10 => {
                        check_token_len("PtgAttrSum", rgce, 2)?;
                        rgce = &rgce[2..];
                        let e = stack.last().ok_or(XlsbError::StackLen)?;
                        let e = formula.split_off(*e);
                        formula.push_str("SUM(");
                        formula.push_str(&e);
                        formula.push(')');
                    }
                    e => return Err(XlsbError::Etpg(e)),
                }
            }
            0x1C => {
                stack.push(formula.len());
                check_token_len("PtgErr", rgce, 1)?;
                let err = rgce[0];
                rgce = &rgce[1..];
                match err {
                    0x00 => formula.push_str("#NULL!"),
                    0x07 => formula.push_str("#DIV/0!"),
                    0x0F => formula.push_str("#VALUE!"),
                    0x17 => formula.push_str("#REF!"),
                    0x1D => formula.push_str("#NAME?"),
                    0x24 => formula.push_str("#NUM!"),
                    0x2A => formula.push_str("#N/A"),
                    0x2B => formula.push_str("#GETTING_DATA"),
                    e => return Err(XlsbError::BErr(e)),
                }
            }
            0x1D => {
                stack.push(formula.len());
                check_token_len("PtgBool", rgce, 1)?;
                formula.push_str(if rgce[0] == 0 { "FALSE" } else { "TRUE" });
                rgce = &rgce[1..];
            }
            0x1E => {
                stack.push(formula.len());
                check_token_len("PtgInt", rgce, 2)?;
                formula.push_str(&format!("{}", read_u16(rgce)));
                rgce = &rgce[2..];
            }
            0x1F => {
                stack.push(formula.len());
                check_token_len("PtgNum", rgce, 8)?;
                formula.push_str(&format!("{}", read_f64(rgce)));
                rgce = &rgce[8..];
            }
            0x20 | 0x40 | 0x60 => {
                // PtgArray: ignore
                stack.push(formula.len());
                check_token_len("PtgArray", rgce, 14)?;
                rgce = &rgce[14..];
            }
            0x21 | 0x22 | 0x41 | 0x42 | 0x61 | 0x62 => {
                let (iftab, argc) = match ptg {
                    0x22 | 0x42 | 0x62 => {
                        check_token_len("PtgFuncVar", rgce, 3)?;
                        let iftab = read_u16(&rgce[1..]) as usize;
                        if iftab >= crate::utils::FTAB_LEN {
                            return Err(XlsbError::IfTab(iftab));
                        }
                        let argc = rgce[0] as usize;
                        rgce = &rgce[3..];
                        (iftab, argc)
                    }
                    _ => {
                        check_token_len("PtgFunc", rgce, 2)?;
                        let iftab = read_u16(rgce) as usize;
                        if iftab >= crate::utils::FTAB_LEN {
                            return Err(XlsbError::IfTab(iftab));
                        }
                        rgce = &rgce[2..];
                        let argc = crate::utils::FTAB_ARGC[iftab] as usize;
                        (iftab, argc)
                    }
                };
                if stack.len() < argc {
                    return Err(XlsbError::StackLen);
                }
                if argc > 0 {
                    let args_start = stack.len() - argc;
                    let mut args = stack.split_off(args_start);
                    let start = args[0];
                    for s in &mut args {
                        *s -= start;
                    }
                    let fargs = formula.split_off(start);
                    stack.push(formula.len());
                    args.push(fargs.len());
                    formula.push_str(crate::utils::FTAB[iftab]);
                    formula.push('(');
                    for w in args.windows(2) {
                        formula.push_str(&fargs[w[0]..w[1]]);
                        formula.push(',');
                    }
                    formula.pop();
                    formula.push(')');
                } else {
                    stack.push(formula.len());
                    formula.push_str(crate::utils::FTAB[iftab]);
                    formula.push_str("()");
                }
            }
            0x23 | 0x43 | 0x63 => {
                check_token_len("PtgName", rgce, 4)?;
                // one-based
                let iname = (read_u32(rgce) as usize).checked_sub(1);
                stack.push(formula.len());
                if let Some(name) = iname.and_then(|i| names.get(i)) {
                    formula.push_str(&name.0);
                }
                rgce = &rgce[4..];
            }
            0x24 | 0x44 | 0x64 => {
                stack.push(formula.len());
                check_token_len("PtgRef", rgce, 6)?;
                push_cell_ref(read_u32(&rgce[0..4]), read_u16(&rgce[4..6]), &mut formula);
                rgce = &rgce[6..];
            }
            0x25 | 0x45 | 0x65 => {
                stack.push(formula.len());
                check_token_len("PtgArea", rgce, 12)?;
                push_cell_ref(read_u32(&rgce[0..4]), read_u16(&rgce[8..10]), &mut formula);
                formula.push(':');
                push_cell_ref(read_u32(&rgce[4..8]), read_u16(&rgce[10..12]), &mut formula);
                rgce = &rgce[12..];
            }
            0x2C | 0x4C | 0x6C => {
                // PtgRefN: like PtgRef, but relative components are signed
                // offsets from `anchor` rather than absolute indices.
                let (row, col) = read_ref_n(rgce, anchor)?;
                stack.push(formula.len());
                push_cell_ref(row, col, &mut formula);
                rgce = &rgce[6..];
            }
            0x2D | 0x4D | 0x6D => {
                // PtgAreaN: the two-corner form of PtgRefN.
                let ((r1, c1), (r2, c2)) = read_area_n(rgce, anchor)?;
                stack.push(formula.len());
                push_cell_ref(r1, c1, &mut formula);
                formula.push(':');
                push_cell_ref(r2, c2, &mut formula);
                rgce = &rgce[12..];
            }
            0x2A | 0x4A | 0x6A => {
                stack.push(formula.len());
                check_token_len("PtgRefErr", rgce, 6)?;
                formula.push_str("#REF!");
                rgce = &rgce[6..];
            }
            0x2B | 0x4B | 0x6B => {
                stack.push(formula.len());
                check_token_len("PtgAreaErr", rgce, 12)?;
                formula.push_str("#REF!");
                rgce = &rgce[12..];
            }
            0x26..=0x29 | 0x46..=0x49 | 0x66..=0x69 => {
                // PtgMemArea, PtgMemErr, PtgMemNoMem or PtgMemFunc, followed
                // by a subexpression of cce bytes. All but PtgMemFunc have 4
                // bytes before cce.
                if !matches!(ptg, 0x29 | 0x49 | 0x69) {
                    check_token_len("PtgMem", rgce, 4)?;
                    rgce = &rgce[4..];
                }
                check_token_len("PtgMem", rgce, 2)?;
                let cce = read_u16(rgce) as usize;
                rgce = &rgce[2..];
                check_token_len("PtgMem subexpression", rgce, cce)?;

                // Limit the nesting of subexpressions so that a deeply nested
                // formula can't overflow the stack.
                if depth >= MAX_FORMULA_DEPTH {
                    return Err(XlsbError::FormulaDepth(MAX_FORMULA_DEPTH));
                }

                let f = parse_formula_at_depth(&rgce[..cce], sheets, names, anchor, depth + 1)?;
                stack.push(formula.len());
                formula.push_str(&f);
                rgce = &rgce[cce..];
            }
            0x39 | 0x59 | 0x79 => {
                // TODO: external workbook ... ignore this formula ...
                stack.push(formula.len());
                check_token_len("PtgNameX", rgce, 6)?;
                formula.push_str("EXTERNAL_WB_NAME");
                rgce = &rgce[6..];
            }
            _ => return Err(XlsbError::Ptg(ptg)),
        }
    }

    if stack.len() == 1 {
        Ok(formula)
    } else {
        Err(XlsbError::StackLen)
    }
}

fn cell_format<'a>(formats: &'a [CellFormat], buf: &[u8]) -> Option<&'a CellFormat> {
    // Parses a Cell (MS-XLSB 2.5.9) and determines if it references a Date format

    // iStyleRef is stored as a 24bit integer starting at the fifth byte
    let style_ref = u32::from_le_bytes([buf[4], buf[5], buf[6], 0]);

    formats.get(style_ref as usize)
}

fn check_for_password_protected<RS: Read + Seek>(reader: &mut RS) -> Result<(), XlsbError> {
    if let Ok(cfb) = CompoundFile::open(reader) {
        if cfb.exists("EncryptedPackage") {
            return Err(XlsbError::Password);
        }
    }

    Ok(())
}

fn xlsx_error_to_xlsb(e: crate::xlsx::XlsxError) -> XlsbError {
    use crate::xlsx::XlsxError;
    match e {
        XlsxError::Io(e) => XlsbError::Io(e),
        XlsxError::Zip(e) => XlsbError::Zip(e),
        XlsxError::Vba(e) => XlsbError::Vba(e),
        XlsxError::Xml(e) => XlsbError::Xml(e),
        XlsxError::XmlAttr(e) => XlsbError::XmlAttr(e),
        XlsxError::Encoding(e) => XlsbError::Xml(e.into()),
        e => XlsbError::FileNotFound(e.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::{
        parse_formula, read_area_n, read_ref_n, shared_formula_anchor_row, XlsbError,
        MAX_FORMULA_DEPTH,
    };
    use crate::utils::{COLUMN_MASK, COL_RELATIVE, ROW_RELATIVE};

    /// Build a column field: a 14-bit column followed by the column and row
    /// relative flags.
    fn col_field(col: u16, row_rel: bool, col_rel: bool) -> u16 {
        let mut field = col & COLUMN_MASK;
        if col_rel {
            field |= COL_RELATIVE;
        }
        if row_rel {
            field |= ROW_RELATIVE;
        }
        field
    }

    /// Build a `PtgRef` token: `row(4) col(2)`.
    fn ptg_ref(ptg: u8, row: u32, col: u16, row_rel: bool, col_rel: bool) -> Vec<u8> {
        let mut token = vec![ptg];
        token.extend_from_slice(&row.to_le_bytes());
        token.extend_from_slice(&col_field(col, row_rel, col_rel).to_le_bytes());
        token
    }

    /// Build a `PtgArea` token: `rwFirst(4) rwLast(4) colFirst(2) colLast(2)`.
    /// `rel` sets both relative flags on both corners.
    fn ptg_area(ptg: u8, first: (u32, u16), last: (u32, u16), rel: bool) -> Vec<u8> {
        let mut token = vec![ptg];
        token.extend_from_slice(&first.0.to_le_bytes());
        token.extend_from_slice(&last.0.to_le_bytes());
        token.extend_from_slice(&col_field(first.1, rel, rel).to_le_bytes());
        token.extend_from_slice(&col_field(last.1, rel, rel).to_le_bytes());
        token
    }

    /// Build a `PtgRefN` token: `row(4) col(2)`.
    ///
    /// A relative `row` or `col` is a signed offset from the anchor cell. An
    /// absolute one is a zero-based index.
    fn ptg_ref_n(ptg: u8, row: i32, col: i16, row_rel: bool, col_rel: bool) -> Vec<u8> {
        let mut token = vec![ptg];
        token.extend_from_slice(&(row as u32).to_le_bytes());
        token.extend_from_slice(&col_field(col as u16, row_rel, col_rel).to_le_bytes());
        token
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_relative_offsets() {
        // Test that PtgRefN relative offsets are applied to the anchor cell.
        let anchor = (5, 2); // C6.

        // One row up, same column.
        let rgce = ptg_ref_n(0x4C, -1, 0, true, true);
        assert_eq!(parse_formula(&rgce, &[], &[], anchor).unwrap(), "C5");

        // One column left, same row.
        let rgce = ptg_ref_n(0x4C, 0, -1, true, true);
        assert_eq!(parse_formula(&rgce, &[], &[], anchor).unwrap(), "B6");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_absolute_components() {
        // Test that absolute PtgRefN components don't depend on the anchor
        // cell.
        let rgce = ptg_ref_n(0x4C, 0, 0, false, false);
        assert_eq!(parse_formula(&rgce, &[], &[], (5, 2)).unwrap(), "$A$1");
        assert_eq!(parse_formula(&rgce, &[], &[], (99, 7)).unwrap(), "$A$1");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_mixed_flags() {
        // Test that a PtgRefN with an absolute column and a relative row is
        // read correctly.
        let rgce = ptg_ref_n(0x4C, -1, 0, true, false);
        assert_eq!(parse_formula(&rgce, &[], &[], (5, 2)).unwrap(), "$A5");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_shifts_with_anchor() {
        // Test that a PtgRefN token gives a different cell for each anchor
        // row, as it does in a shared formula filled down a column.
        let rgce = ptg_ref_n(0x4C, -1, 0, true, true);
        let formulas: Vec<String> = (5..9)
            .map(|row| parse_formula(&rgce, &[], &[], (row, 2)).unwrap())
            .collect();
        assert_eq!(formulas, ["C5", "C6", "C7", "C8"]);
    }

    #[test]
    fn test_parse_formula_ptg_ref_flags() {
        // Test that each component of a PtgRef is marked by its own flag.
        let cases = [
            (true, true, "C2"),
            (false, false, "$C$2"),
            (true, false, "$C2"),
            (false, true, "C$2"),
        ];
        for (row_rel, col_rel, expected) in cases {
            let rgce = ptg_ref(0x44, 1, 2, row_rel, col_rel);
            assert_eq!(parse_formula(&rgce, &[], &[], (0, 0)).unwrap(), expected);
        }
    }

    #[test]
    fn test_parse_formula_ptg_area_corners() {
        // Test that both corners of a PtgArea are read correctly, including
        // the last cell of a worksheet.
        let rgce = ptg_area(0x45, (3, 3), (3, 7), true);
        assert_eq!(parse_formula(&rgce, &[], &[], (0, 0)).unwrap(), "D4:H4");

        let rgce = ptg_area(0x45, (0, 0), (1048575, 16383), false);
        assert_eq!(
            parse_formula(&rgce, &[], &[], (0, 0)).unwrap(),
            "$A$1:$XFD$1048576"
        );
    }

    #[test]
    fn test_parse_formula_3d_references() {
        // Test that 3-D references keep their sheet and column.
        let sheets = ["Summary".to_string(), "Data".to_string()];

        // PtgRef3d: ixti(2) rw(4) col(2).
        let mut rgce = vec![0x5A, 0x00, 0x00];
        rgce.extend_from_slice(&24u32.to_le_bytes());
        rgce.extend_from_slice(&col_field(3, true, true).to_le_bytes());
        assert_eq!(
            parse_formula(&rgce, &sheets, &[], (0, 0)).unwrap(),
            "Summary!D25"
        );

        // PtgArea3d: ixti(2) rwFirst(4) rwLast(4) colFirst(2) colLast(2).
        let mut rgce = vec![0x5B, 0x01, 0x00];
        rgce.extend_from_slice(&0u32.to_le_bytes());
        rgce.extend_from_slice(&1048575u32.to_le_bytes());
        rgce.extend_from_slice(&col_field(2, false, false).to_le_bytes());
        rgce.extend_from_slice(&col_field(9, false, false).to_le_bytes());
        assert_eq!(
            parse_formula(&rgce, &sheets, &[], (0, 0)).unwrap(),
            "Data!$C$1:$J$1048576"
        );
    }

    #[test]
    fn test_read_ref_n_truncated_token() {
        // Test that truncated PtgRefN and PtgAreaN operands return an error.
        assert!(read_ref_n(&[0; 5], (0, 0)).is_err());
        assert!(read_area_n(&[0; 11], (0, 0)).is_err());
    }

    #[test]
    fn test_parse_formula_comparison_operators() {
        // Test that the comparison operator tokens are written with the right
        // symbols. MS-XLSB assigns PtgGe = 0x0C and PtgGt = 0x0D.
        let lhs = ptg_ref_n(0x4C, 0, 0, true, true);
        let rhs = ptg_ref_n(0x4C, -1, 0, true, true);
        let formula_with = |operator: u8| {
            let mut rgce = lhs.clone();
            rgce.extend_from_slice(&rhs);
            rgce.push(operator);
            parse_formula(&rgce, &[], &[], (5, 2)).unwrap()
        };
        assert_eq!(formula_with(0x0C), "C6>=C5");
        assert_eq!(formula_with(0x0D), "C6>C5");
        assert_eq!(formula_with(0x09), "C6<C5");
        assert_eq!(formula_with(0x0A), "C6<=C5");
        assert_eq!(formula_with(0x0B), "C6=C5");
        assert_eq!(formula_with(0x0E), "C6<>C5");
    }

    #[test]
    fn test_xlsb_formula_string_with_quotes() {
        // Test that a double quote in a PtgStr string literal is doubled in the
        // formula text, as Excel writes it.
        let mut rgce = vec![0x17, 3, 0];
        for c in "a\"b".encode_utf16() {
            rgce.extend_from_slice(&c.to_le_bytes());
        }
        assert_eq!(parse_formula(&rgce, &[], &[], (0, 0)).unwrap(), r#""a""b""#);

        // A literal that is only a quote.
        let rgce = [0x17, 1, 0, b'"', 0];
        assert_eq!(parse_formula(&rgce, &[], &[], (0, 0)).unwrap(), r#""""""#);
    }

    #[test]
    fn test_shared_formula_anchor_row() {
        // Test that a lone PtgExp is recognised as a shared formula cell and
        // the first row of its shared formula's range is read.
        let rgce = [0x01u8, 0x02, 0x00, 0x00, 0x00];
        assert_eq!(shared_formula_anchor_row(&rgce), Some(2));

        // An ordinary reference isn't a shared formula cell.
        let rgce = ptg_ref_n(0x4C, 0, 0, true, true);
        assert_eq!(shared_formula_anchor_row(&rgce), None);

        // An empty token stream, and a PtgExp too short to hold a row.
        assert_eq!(shared_formula_anchor_row(&[]), None);
        assert_eq!(shared_formula_anchor_row(&[0x01, 0x00]), None);
    }

    #[test]
    fn test_parse_formula_ptg_exp_truncated() {
        // Test that a PtgExp too short to hold its row returns an error
        // instead of panicking, both on its own and after another token.
        assert!(parse_formula(&[0x01, 0x00], &[], &[], (0, 0)).is_err());

        let mut rgce = ptg_ref_n(0x4C, 0, 0, true, true);
        rgce.extend_from_slice(&[0x01, 0x00, 0x00]);
        assert!(parse_formula(&rgce, &[], &[], (0, 0)).is_err());
    }

    #[test]
    fn test_parse_formula_truncated_tokens() {
        // Test that each token parses when complete and returns an error
        // instead of panicking when its operand is cut short. See issue #847.
        let sheets = ["Sheet1".to_string()];
        let names = [("Name1".to_string(), String::new())];
        let int1 = [0x1E, 0x01, 0x00];

        // (tokens before, token under test)
        let mem_area = [0x26, 0, 0, 0, 0, 0x03, 0x00, 0x1E, 0x01, 0x00];
        let cases: [(&[u8], &[u8]); 24] = [
            // PtgRef3d.
            (&[], &[0x5A, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgArea3d.
            (&[], &[0x5B, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgRefErr3d.
            (&[], &[0x5C, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgAreaErr3d.
            (&[], &[0x5D, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgStr.
            (&[], &[0x17, 0x02, 0x00, b'a', 0x00, b'b', 0x00]),
            // PtgList.
            (&[], &[0x18, 0x19, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgSxName.
            (&[], &[0x18, 0x1D, 0, 0, 0, 0]),
            // PtgAttrSemi.
            (&int1, &[0x19, 0x01, 0x00, 0x00]),
            // PtgAttrChoose.
            (&int1, &[0x19, 0x04, 0x00, 0x00, 0x00, 0x00]),
            // PtgAttrSum.
            (&int1, &[0x19, 0x10, 0x00, 0x00]),
            // PtgErr.
            (&[], &[0x1C, 0x07]),
            // PtgBool.
            (&[], &[0x1D, 0x01]),
            // PtgInt.
            (&[], &int1),
            // PtgNum.
            (&[], &[0x1F, 0, 0, 0, 0, 0, 0, 0xF0, 0x3F]),
            // PtgArray.
            (&[], &[0x20, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgFunc, PI().
            (&[], &[0x21, 0x13, 0x00]),
            // PtgFuncVar, SUM().
            (&int1, &[0x22, 0x01, 0x04, 0x00]),
            // PtgName.
            (&[], &[0x23, 0x01, 0x00, 0x00, 0x00]),
            // PtgRef.
            (&[], &[0x24, 0, 0, 0, 0, 0, 0]),
            // PtgArea.
            (&[], &[0x25, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgRefErr.
            (&[], &[0x2A, 0, 0, 0, 0, 0, 0]),
            // PtgAreaErr.
            (&[], &[0x2B, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
            // PtgMemArea.
            (&[], &mem_area),
            // PtgMemFunc.
            (&[], &[0x29, 0x03, 0x00, 0x1E, 0x01, 0x00]),
        ];
        // PtgNameX.
        let name_x = [0x39, 0, 0, 0, 0, 0, 0];

        for (before, token) in cases.iter().copied().chain([(&[][..], &name_x[..])]) {
            let mut rgce = before.to_vec();
            rgce.extend_from_slice(token);
            assert!(
                parse_formula(&rgce, &sheets, &names, (0, 0)).is_ok(),
                "{rgce:02X?}"
            );
            for len in 1..token.len() {
                let mut rgce = before.to_vec();
                rgce.extend_from_slice(&token[..len]);
                assert!(
                    parse_formula(&rgce, &sheets, &names, (0, 0)).is_err(),
                    "{rgce:02X?}"
                );
            }
        }
    }

    #[test]
    fn test_parse_formula_out_of_range_indexes() {
        // Test that a sheet or function index past its table returns an error
        // instead of panicking, and that a name index of 0 is not used. See
        // issue #847.
        let sheets = ["Sheet1".to_string()];

        // PtgRef3d, PtgArea3d, PtgRefErr3d and PtgAreaErr3d with ixti 1.
        for (ptg, len) in [(0x5A, 8), (0x5B, 14), (0x5C, 8), (0x5D, 14)] {
            let mut rgce = vec![ptg, 0x01, 0x00];
            rgce.resize(1 + len, 0);
            assert!(parse_formula(&rgce, &sheets, &[], (0, 0)).is_err());
            assert!(parse_formula(&rgce, &[], &[], (0, 0)).is_err());
        }

        // PtgFunc with the first index past the function table.
        let iftab = crate::utils::FTAB_LEN as u16;
        let mut rgce = vec![0x21];
        rgce.extend_from_slice(&iftab.to_le_bytes());
        assert!(matches!(
            parse_formula(&rgce, &[], &[], (0, 0)),
            Err(XlsbError::IfTab(485))
        ));

        // PtgFuncVar with one argument and an index past the function table.
        for iftab in [crate::utils::FTAB_LEN as u16, 0xFFFF] {
            let mut rgce = vec![0x1E, 0x01, 0x00, 0x22, 0x01];
            rgce.extend_from_slice(&iftab.to_le_bytes());
            assert!(matches!(
                parse_formula(&rgce, &[], &[], (0, 0)),
                Err(XlsbError::IfTab(_))
            ));
        }

        // PtgName is one-based, so 0 names nothing.
        let names = [("Name1".to_string(), String::new())];
        let rgce = [0x23, 0x00, 0x00, 0x00, 0x00];
        assert_eq!(parse_formula(&rgce, &[], &names, (0, 0)).unwrap(), "");
    }

    #[test]
    fn test_parse_formula_nested_depth() {
        // Test that PtgMemFunc subexpressions nested up to the maximum depth
        // still parses. See issue #847.
        let mut rgce = vec![0x1E, 0x01, 0x00];
        for _ in 0..MAX_FORMULA_DEPTH {
            let cce = rgce.len() as u16;
            let mut token = vec![0x29];
            token.extend_from_slice(&cce.to_le_bytes());
            rgce.splice(0..0, token);
        }

        assert_eq!(parse_formula(&rgce, &[], &[], (0, 0)).unwrap(), "1");
    }
}
