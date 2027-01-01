// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

//! A module to parse Open Document Spreadsheets
//!
/// # Reference
///
/// OASIS Open Document Format for Office Application 1.2 ([ODF 1.2]).
///
/// [ODF 1.2]: http://docs.oasis-open.org/office/v1.2/OpenDocument-v1.2.pdf
///
use std::collections::{BTreeMap, HashMap};
use std::io::{BufReader, Read, Seek};

use log::warn;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::QName;
use quick_xml::Reader as XmlReader;
use zip::read::{ZipArchive, ZipFile};
use zip::result::ZipError;

use crate::attrs::{decode_attr, RawAttributes};
#[cfg(feature = "picture")]
use crate::utils::{picture_extension, zip_entry_by_index};
use crate::utils::{unescape_entity_to_buffer, zip_entry_by_name};
use crate::vba::VbaProject;
use crate::{
    CellErrorType, Data, DataType, HeaderRow, Metadata, Range, Reader, Sheet, SheetType,
    SheetVisible, WorkbookProperties, MAX_CELLS,
};
use std::marker::PhantomData;

const MIMETYPE: &[u8] = b"application/vnd.oasis.opendocument.spreadsheet";

/// Maximum number of rows allowed in an ODS file (matches XLSX limit).
const MAX_ROWS: u32 = 1_048_576;

/// Maximum number of columns allowed in an ODS file (matches XLSX limit).
const MAX_COLUMNS: u32 = 16_384;

/// Maximum number of spaces that `text:s` elements can add to a cell. This is
/// the maximum length of a cell string in Excel.
const MAX_CELL_SPACES: usize = 32_767;

/// Maximum total number of string bytes that repeated cells and rows can copy
/// across a workbook.
const MAX_REPEATED_STRING_BYTES: usize = 64 * 1024 * 1024;

/// Maximum size of the `meta.xml` document properties part.
const MAX_META_XML_SIZE: u64 = 1024 * 1024;

type OdsReader<'a, RS> = XmlReader<BufReader<ZipFile<'a, RS>>>;

/// An enum for ODS specific errors.
#[derive(Debug)]
#[non_exhaustive]
pub enum OdsError {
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

    /// A wrapper for a variety of [`std::string::ParseError`] errors when
    /// parsing strings.
    Parse(std::string::ParseError),

    /// A wrapper for a variety of [`std::num::ParseIntError`] errors when
    /// parsing integers.
    ParseInt(std::num::ParseIntError),

    /// A wrapper for a variety of [`std::num::ParseFloatError`] errors when
    /// parsing floats.
    ParseFloat(std::num::ParseFloatError),

    /// A wrapper for a variety of [`std::str::ParseBoolError`] errors when
    /// parsing booleans.
    ParseBool(std::str::ParseBoolError),

    /// Invalid MIME type.
    InvalidMime(Vec<u8>),

    /// File not found in the zip container.
    FileNotFound(&'static str),

    /// Unexpected end of XML file, usually when an end tag is missing.
    Eof(&'static str),

    /// Unexpected value.
    Mismatch {
        /// The expected value.
        expected: &'static str,

        /// The value found.
        found: String,
    },

    /// Workbook is password protected.
    Password,

    /// Specified worksheet was not found.
    WorksheetNotFound(String),

    /// File exceeds maximum cell count.
    CellLimitExceeded {
        /// Number of cells requested.
        requested: usize,

        /// Maximum allowed cells.
        max: usize,
    },

    /// Repeated cell strings exceed the maximum total byte size.
    StringLimitExceeded {
        /// Number of repeated string bytes requested.
        requested: usize,

        /// Maximum allowed bytes.
        max: usize,
    },
}

/// Ods reader options
#[derive(Debug, Default)]
#[non_exhaustive]
struct OdsOptions {
    pub header_row: HeaderRow,
}

from_err!(std::io::Error, OdsError, Io);
from_err!(zip::result::ZipError, OdsError, Zip);
from_err!(quick_xml::Error, OdsError, Xml);
from_err!(std::str::ParseBoolError, OdsError, ParseBool);
from_err!(std::num::ParseFloatError, OdsError, ParseFloat);
from_err!(std::num::ParseIntError, OdsError, ParseInt);
from_err!(quick_xml::events::attributes::AttrError, OdsError, XmlAttr);
from_err!(quick_xml::encoding::EncodingError, OdsError, Xml);

impl std::fmt::Display for OdsError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            OdsError::Io(e) => write!(f, "I/O error: {e}"),
            OdsError::Zip(e) => write!(f, "Zip error: {e:?}"),
            OdsError::Xml(e) => write!(f, "Xml error: {e}"),
            OdsError::XmlAttr(e) => write!(f, "Xml attribute error: {e}"),
            OdsError::Parse(e) => write!(f, "Parse string error: {e}"),
            OdsError::ParseInt(e) => write!(f, "Parse integer error: {e}"),
            OdsError::ParseFloat(e) => write!(f, "Parse float error: {e}"),
            OdsError::ParseBool(e) => write!(f, "Parse bool error: {e}"),
            OdsError::InvalidMime(mime) => write!(f, "Invalid MIME type: {mime:?}"),
            OdsError::FileNotFound(file) => write!(f, "'{file}' file not found in archive"),
            OdsError::Eof(node) => write!(f, "Expecting '{node}' node, found end of xml file"),
            OdsError::Mismatch { expected, found } => {
                write!(f, "Expecting '{expected}', found '{found}'")
            }
            OdsError::Password => write!(f, "Workbook is password protected"),
            OdsError::WorksheetNotFound(name) => write!(f, "Worksheet '{name}' not found"),
            OdsError::CellLimitExceeded { requested, max } => {
                write!(
                    f,
                    "Cell limit exceeded ({requested} cells requested, max {max})"
                )
            }
            OdsError::StringLimitExceeded { requested, max } => {
                write!(
                    f,
                    "Repeated string limit exceeded ({requested} bytes requested, max {max})"
                )
            }
        }
    }
}

impl std::error::Error for OdsError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            OdsError::Io(e) => Some(e),
            OdsError::Zip(e) => Some(e),
            OdsError::Xml(e) => Some(e),
            OdsError::Parse(e) => Some(e),
            OdsError::ParseInt(e) => Some(e),
            OdsError::ParseFloat(e) => Some(e),
            _ => None,
        }
    }
}

/// An `OpenDocument` Spreadsheet document parser
///
/// # Reference
///
/// OASIS Open Document Format for Office Application 1.2 ([ODF 1.2]).
///
/// [ODF 1.2]: http://docs.oasis-open.org/office/v1.2/OpenDocument-v1.2.pdf
///
pub struct Ods<RS> {
    sheets: BTreeMap<String, (Range<Data>, Range<String>)>,
    metadata: Metadata,
    marker: PhantomData<RS>,
    #[cfg(feature = "picture")]
    pictures: Option<Vec<(String, Vec<u8>)>>,
    /// Raw `meta.xml` document properties, parsed on demand.
    meta_xml: Option<Vec<u8>>,
    /// Reader options
    options: OdsOptions,
}

impl<RS> Ods<RS> {
    /// Get the workbook document properties.
    ///
    /// Read the document properties, such as the creator, title and
    /// application, and any custom document properties, into a
    /// [`WorkbookProperties`] struct. Missing fields are returned as `None`.
    ///
    /// See [`Xlsx::workbook_properties()`](crate::Xlsx::workbook_properties)
    /// for an example.
    ///
    pub fn workbook_properties(&self) -> Result<WorkbookProperties, OdsError> {
        let mut props = WorkbookProperties::default();
        if let Some(meta_xml) = &self.meta_xml {
            read_meta_properties(meta_xml, &mut props)?;
        }
        Ok(props)
    }
}

impl<RS> Reader<RS> for Ods<RS>
where
    RS: Read + Seek,
{
    type Error = OdsError;

    fn new(reader: RS) -> Result<Self, OdsError> {
        let mut zip = ZipArchive::new(reader)?;

        // check mimetype
        match zip_entry_by_name(&mut zip, "mimetype") {
            Ok(mut f) => {
                let mut buf = [0u8; 46];
                f.read_exact(&mut buf)?;
                if &buf[..] != MIMETYPE {
                    return Err(OdsError::InvalidMime(buf.to_vec()));
                }
            }
            Err(ZipError::FileNotFound) => return Err(OdsError::FileNotFound("mimetype")),
            Err(e) => return Err(OdsError::Zip(e)),
        }

        check_for_password_protected(&mut zip)?;

        #[cfg(feature = "picture")]
        let pictures = read_pictures(&mut zip)?;

        let meta_xml = read_meta_xml(&mut zip);

        let Content {
            sheets,
            sheets_metadata,
            defined_names,
        } = parse_content(zip)?;
        let metadata = Metadata {
            sheets: sheets_metadata,
            names: defined_names,
        };

        Ok(Ods {
            marker: PhantomData,
            metadata,
            sheets,
            #[cfg(feature = "picture")]
            pictures,
            meta_xml,
            options: OdsOptions::default(),
        })
    }

    fn with_header_row(&mut self, header_row: HeaderRow) -> &mut Self {
        self.options.header_row = header_row;
        self
    }

    /// Gets `VbaProject`
    fn vba_project(&mut self) -> Result<Option<VbaProject>, OdsError> {
        Ok(None)
    }

    /// Read sheets from workbook.xml and get their corresponding path from relationships
    fn metadata(&self) -> &Metadata {
        &self.metadata
    }

    /// Read worksheet data in corresponding worksheet path
    fn worksheet_range(&mut self, name: &str) -> Result<Range<Data>, OdsError> {
        let sheet = self
            .sheets
            .get(name)
            .ok_or_else(|| OdsError::WorksheetNotFound(name.into()))?
            .0
            .to_owned();

        match self.options.header_row {
            HeaderRow::FirstNonEmptyRow => Ok(sheet),
            HeaderRow::Row(header_row_idx) => {
                // If `header_row` is a row index, adjust the range
                if let (Some(start), Some(end)) = (sheet.start(), sheet.end()) {
                    Ok(sheet.range((header_row_idx, start.1), end))
                } else {
                    Ok(sheet)
                }
            }
        }
    }

    fn worksheets(&mut self) -> Vec<(String, Range<Data>)> {
        // The sheets are stored by name, so take the workbook order from the
        // metadata.
        self.metadata
            .sheets
            .iter()
            .filter_map(|sheet| {
                let (range, _formula) = self.sheets.get(&sheet.name)?;
                Some((sheet.name.clone(), range.clone()))
            })
            .collect()
    }

    /// Read worksheet data in corresponding worksheet path
    fn worksheet_formula(&mut self, name: &str) -> Result<Range<String>, OdsError> {
        self.sheets
            .get(name)
            .ok_or_else(|| OdsError::WorksheetNotFound(name.into()))
            .map(|r| r.1.to_owned())
    }

    #[cfg(feature = "picture")]
    fn pictures(&self) -> Option<Vec<(String, Vec<u8>)>> {
        self.pictures.to_owned()
    }
}

struct Content {
    sheets: BTreeMap<String, (Range<Data>, Range<String>)>,
    sheets_metadata: Vec<Sheet>,
    defined_names: Vec<(String, String)>,
}

/// Check password protection
fn check_for_password_protected<RS: Read + Seek>(zip: &mut ZipArchive<RS>) -> Result<(), OdsError> {
    let mut reader = match zip_entry_by_name(zip, "META-INF/manifest.xml") {
        Ok(f) => {
            let mut r = XmlReader::from_reader(BufReader::new(f));
            let config = r.config_mut();
            config.check_end_names = false;
            config.trim_text(false);
            config.check_comments = false;
            config.expand_empty_elements = true;
            r
        }
        Err(ZipError::FileNotFound) => return Err(OdsError::FileNotFound("META-INF/manifest.xml")),
        Err(e) => return Err(OdsError::Zip(e)),
    };

    let mut buf = Vec::new();
    let mut inner = Vec::new();
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if e.name() == QName("manifest:file-entry") => {
                loop {
                    match reader.read_event_into(&mut inner) {
                        Ok(Event::Start(e)) if e.name() == QName("manifest:encryption-data") => {
                            return Err(OdsError::Password)
                        }
                        Ok(Event::Eof) => break,
                        Err(e) => return Err(OdsError::Xml(e)),
                        _ => (),
                    }
                }
                inner.clear();
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(OdsError::Xml(e)),
            _ => (),
        }
        buf.clear();
    }

    Ok(())
}

/// Parses content.xml and store the result in `self.content`
fn parse_content<RS: Read + Seek>(mut zip: ZipArchive<RS>) -> Result<Content, OdsError> {
    let mut reader = match zip_entry_by_name(&mut zip, "content.xml") {
        Ok(f) => {
            let mut r = XmlReader::from_reader(BufReader::new(f));
            let config = r.config_mut();
            config.check_end_names = false;
            config.trim_text(false);
            config.check_comments = false;
            config.expand_empty_elements = true;
            r
        }
        Err(ZipError::FileNotFound) => return Err(OdsError::FileNotFound("content.xml")),
        Err(e) => return Err(OdsError::Zip(e)),
    };
    let mut buf = Vec::with_capacity(1024);
    let mut sheets = BTreeMap::new();
    let mut defined_names = Vec::new();
    let mut sheets_metadata = Vec::new();
    let mut styles = HashMap::new();
    let mut style_name: Option<String> = None;
    let mut repeated_string_bytes = 0usize;
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if e.name() == QName("style:style") => {
                style_name = e.raw_attr("style:name")?.map(decode_attr).transpose()?;
            }
            Ok(Event::Start(e))
                if style_name.is_some() && e.name() == QName("style:table-properties") =>
            {
                let visible = match e.raw_attr("table:display")? {
                    Some(v) => {
                        if decode_attr(v)?.parse()? {
                            SheetVisible::Visible
                        } else {
                            SheetVisible::Hidden
                        }
                    }
                    None => SheetVisible::Visible,
                };
                styles.insert(style_name.clone(), visible);
            }
            Ok(Event::Start(e)) if e.name() == QName("table:table") => {
                let visible = styles
                    .get(
                        &e.raw_attr("table:style-name")?
                            .map(decode_attr)
                            .transpose()?,
                    )
                    .cloned()
                    .unwrap_or(SheetVisible::Visible);
                if let Some(v) = e.raw_attr("table:name")? {
                    let name = decode_attr(v)?;
                    let (range, formulas) = read_table(&mut reader, &mut repeated_string_bytes)?;
                    sheets_metadata.push(Sheet {
                        name: name.clone(),
                        typ: SheetType::WorkSheet,
                        visible,
                    });
                    sheets.insert(name, (range, formulas));
                }
            }
            Ok(Event::Start(e)) if e.name() == QName("table:named-expressions") => {
                defined_names = read_named_expressions(&mut reader)?;
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(OdsError::Xml(e)),
            _ => (),
        }
        buf.clear();
    }
    Ok(Content {
        sheets,
        sheets_metadata,
        defined_names,
    })
}

/// Returns the number of heap-allocated string bytes owned by a cell value.
trait StringBytes {
    fn string_bytes(&self) -> usize;
}

impl StringBytes for Data {
    fn string_bytes(&self) -> usize {
        match self {
            Data::String(s)
            | Data::DateTimeIso(s)
            | Data::DurationIso(s)
            | Data::Error(CellErrorType::Other(s)) => s.len(),
            _ => 0,
        }
    }
}

impl StringBytes for String {
    fn string_bytes(&self) -> usize {
        self.len()
    }
}

/// Check that adding `added` bytes of repeated cell strings stays within the
/// workbook limit.
fn check_repeated_string_bytes(
    repeated_string_bytes: &mut usize,
    added: usize,
) -> Result<(), OdsError> {
    let requested = repeated_string_bytes.saturating_add(added);
    if requested > MAX_REPEATED_STRING_BYTES {
        return Err(OdsError::StringLimitExceeded {
            requested,
            max: MAX_REPEATED_STRING_BYTES,
        });
    }
    *repeated_string_bytes = requested;
    Ok(())
}

fn read_table<RS>(
    reader: &mut OdsReader<'_, RS>,
    repeated_string_bytes: &mut usize,
) -> Result<(Range<Data>, Range<String>), OdsError>
where
    RS: Read + Seek,
{
    let mut cells = Vec::new();
    let mut rows_repeats = Vec::new();
    let mut formulas = Vec::new();
    let mut cols = Vec::new();
    let mut buf = Vec::with_capacity(1024);
    let mut row_buf = Vec::with_capacity(1024);
    let mut cell_buf = Vec::with_capacity(1024);
    let mut total_rows = 0;
    cols.push(0);
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) if e.name() == QName("table:table-row") => {
                let row_repeats = match e.raw_attr("table:number-rows-repeated")? {
                    Some(v) => decode_attr(v)?.parse()?,
                    None => 1,
                };

                // Cap row_repeats so total rows don't exceed MAX_ROWS
                let remaining_rows = (MAX_ROWS as usize).saturating_sub(total_rows);
                let capped_repeats = row_repeats.min(remaining_rows);
                if capped_repeats < row_repeats {
                    warn!(
                        "ods row repeat count capped ({row_repeats} -> {capped_repeats}, max rows {MAX_ROWS})"
                    );
                }
                total_rows = total_rows.saturating_add(capped_repeats);

                read_row(
                    reader,
                    &mut row_buf,
                    &mut cell_buf,
                    &mut cells,
                    &mut formulas,
                    repeated_string_bytes,
                )?;
                cols.push(cells.len());
                rows_repeats.push(capped_repeats);
            }
            Ok(Event::End(e)) if e.name() == QName("table:table") => break,
            Err(e) => return Err(OdsError::Xml(e)),
            Ok(Event::Eof) => return Err(OdsError::Eof("table:table")),
            Ok(_) => (),
        }
        buf.clear();
    }
    Ok((
        get_range(cells, &cols, &rows_repeats, repeated_string_bytes)?,
        get_range(formulas, &cols, &rows_repeats, repeated_string_bytes)?,
    ))
}

fn is_empty_row<T: Default + Clone + PartialEq>(row: &[T]) -> bool {
    row.iter().all(|x| x == &T::default())
}

fn get_range<T: Default + Clone + PartialEq + StringBytes>(
    mut cells: Vec<T>,
    cols: &[usize],
    rows_repeats: &[usize],
    repeated_string_bytes: &mut usize,
) -> Result<Range<T>, OdsError> {
    // find smallest area with non empty Cells
    let mut row_min = None;
    let mut row_max = 0;
    let mut col_min = usize::MAX;
    let mut col_max = 0;
    let mut first_empty_rows_repeated = 0;
    {
        for (i, w) in cols.windows(2).enumerate() {
            let row = &cells[w[0]..w[1]];
            if let Some(p) = row.iter().position(|c| c != &T::default()) {
                if row_min.is_none() {
                    row_min = Some(i);
                    first_empty_rows_repeated =
                        rows_repeats.iter().take(i).sum::<usize>().saturating_sub(i);
                }
                row_max = i;
                if p < col_min {
                    col_min = p;
                }
                if let Some(p) = row.iter().rposition(|c| c != &T::default()) {
                    if p > col_max {
                        col_max = p;
                    }
                }
            }
        }
    }
    let Some(row_min) = row_min else {
        return Ok(Range::default());
    };

    // rebuild cells into its smallest non empty area
    let row_width = col_max + 1 - col_min;
    let cells_len = (row_max + 1 - row_min).saturating_mul(row_width);
    {
        let mut new_cells = Vec::with_capacity(cells_len.min(MAX_CELLS));
        let empty_cells = vec![T::default(); col_max + 1];
        let mut empty_row_repeats = 0_usize;
        let mut consecutive_empty_rows = 0_usize;
        for (w, row_repeats) in cols
            .windows(2)
            .skip(row_min)
            .take(row_max + 1)
            .zip(rows_repeats.iter().skip(row_min).take(row_max + 1))
        {
            let row = &mut cells[w[0]..w[1]];
            let row_repeats = *row_repeats;

            if is_empty_row(row) {
                empty_row_repeats = empty_row_repeats.saturating_add(row_repeats);
                consecutive_empty_rows += 1;
                continue;
            }

            if empty_row_repeats > 0 {
                // Check if expanding empty rows would exceed MAX_CELLS
                let cells_to_add = empty_row_repeats.saturating_mul(row_width);
                if new_cells.len().saturating_add(cells_to_add) > MAX_CELLS {
                    return Err(OdsError::CellLimitExceeded {
                        requested: new_cells.len().saturating_add(cells_to_add),
                        max: MAX_CELLS,
                    });
                }
                row_max = row_max + empty_row_repeats - consecutive_empty_rows;
                for _ in 0..empty_row_repeats {
                    new_cells.extend_from_slice(&empty_cells[col_min..]);
                }
                empty_row_repeats = 0;
                consecutive_empty_rows = 0;
            }

            if row_repeats > 1 {
                row_max = row_max + row_repeats - 1;
            }

            // Check if expanding this row would exceed MAX_CELLS
            let cells_to_add = row_repeats.saturating_mul(row_width);
            if new_cells.len().saturating_add(cells_to_add) > MAX_CELLS {
                return Err(OdsError::CellLimitExceeded {
                    requested: new_cells.len().saturating_add(cells_to_add),
                    max: MAX_CELLS,
                });
            }

            let end = row.len().min(col_max + 1);
            if row_repeats > 1 {
                // Count string bytes copied into additional repeated rows.
                let row_bytes = row[col_min..end]
                    .iter()
                    .fold(0usize, |acc, cell| acc.saturating_add(cell.string_bytes()));
                let added_bytes = row_bytes.saturating_mul(row_repeats - 1);
                check_repeated_string_bytes(repeated_string_bytes, added_bytes)?;
            }

            if row_repeats > 0 {
                for _ in 1..row_repeats {
                    new_cells.extend_from_slice(&row[col_min..end]);
                    new_cells.extend_from_slice(&empty_cells[end..]);
                }
                new_cells.extend(row[col_min..end].iter_mut().map(std::mem::take));
                new_cells.extend_from_slice(&empty_cells[end..]);
            }
        }
        cells = new_cells;
    }
    let row_min = row_min + first_empty_rows_repeated;
    let row_max = row_max + first_empty_rows_repeated;
    Ok(Range {
        start: (row_min as u32, col_min as u32),
        end: (row_max as u32, col_max as u32),
        inner: cells,
    })
}

fn read_row<RS>(
    reader: &mut OdsReader<'_, RS>,
    row_buf: &mut Vec<u8>,
    cell_buf: &mut Vec<u8>,
    cells: &mut Vec<Data>,
    formulas: &mut Vec<String>,
    repeated_string_bytes: &mut usize,
) -> Result<(), OdsError>
where
    RS: Read + Seek,
{
    let mut empty_col_repeats = 0;
    let row_start = cells.len();
    loop {
        row_buf.clear();
        match reader.read_event_into(row_buf) {
            Ok(Event::Start(e))
                if e.name() == QName("table:table-cell")
                    || e.name() == QName("table:covered-table-cell") =>
            {
                let repeats = match e.raw_attr("table:number-columns-repeated")? {
                    Some(v) => v.parse()?,
                    None => 1,
                };

                let (value, formula, is_closed) = get_datatype(reader, &e, cell_buf)?;

                // Cap empty_col_repeats to not exceed MAX_COLUMNS
                let current_cols = cells.len() - row_start;
                let remaining = (MAX_COLUMNS as usize).saturating_sub(current_cols);
                let capped_empty = empty_col_repeats.min(remaining);
                if capped_empty < empty_col_repeats {
                    warn!(
                        "ods column repeat count capped ({empty_col_repeats} -> {capped_empty}, max columns {MAX_COLUMNS})"
                    );
                }

                for _ in 0..capped_empty {
                    cells.push(Data::Empty);
                    formulas.push("".to_string());
                }
                empty_col_repeats = 0;

                // Cap repeats to not exceed MAX_COLUMNS
                let current_cols = cells.len() - row_start;
                let remaining = (MAX_COLUMNS as usize).saturating_sub(current_cols);
                let capped_repeats = repeats.min(remaining);
                if capped_repeats < repeats {
                    warn!(
                        "ods column repeat count capped ({repeats} -> {capped_repeats}, max columns {MAX_COLUMNS})"
                    );
                }

                if value.is_empty() && formula.is_empty() {
                    empty_col_repeats = capped_repeats;
                } else if capped_repeats > 0 {
                    if capped_repeats > 1 {
                        // Count string bytes copied into additional repeated columns.
                        let cell_bytes =
                            value.string_bytes().saturating_add(formula.string_bytes());
                        let added_bytes = cell_bytes.saturating_mul(capped_repeats - 1);
                        check_repeated_string_bytes(repeated_string_bytes, added_bytes)?;

                        for _ in 1..capped_repeats {
                            cells.push(value.clone());
                            formulas.push(formula.clone());
                        }
                    }
                    cells.push(value);
                    formulas.push(formula);
                }
                if !is_closed {
                    reader.read_to_end_into(e.name(), cell_buf)?;
                }
            }
            Ok(Event::Text(e))
                if e.bytes()
                    .all(|byte| matches!(byte, b' ' | b'\t' | b'\r' | b'\n')) => {}
            Ok(Event::End(e)) if e.name() == QName("table:table-row") => break,
            Err(e) => return Err(OdsError::Xml(e)),
            Ok(e) => {
                return Err(OdsError::Mismatch {
                    expected: "table-cell",
                    found: format!("{e:?}"),
                });
            }
        }
    }
    Ok(())
}

/// Converts table-cell element into a `Data`
///
/// ODF 1.2-19.385
fn get_datatype<RS>(
    reader: &mut OdsReader<'_, RS>,
    e: &BytesStart<'_>,
    buf: &mut Vec<u8>,
) -> Result<(Data, String, bool), OdsError>
where
    RS: Read + Seek,
{
    let mut is_string = false;
    let mut is_error = false;
    let mut is_value_set = false;
    let mut val = Data::Empty;
    let mut formula = String::new();
    for attr in e.iter_raw_attrs() {
        let (key, value) = attr?;
        match key {
            "office:value" if !is_value_set => {
                val = Data::Float(
                    fast_float2::parse(value.as_bytes())
                        .map_err(|_| OdsError::ParseFloat(value.parse::<f64>().unwrap_err()))?,
                );
                is_value_set = true;
            }
            "office:string-value" | "office:date-value" | "office:time-value" if !is_value_set => {
                let attr = decode_attr(value)?;
                val = match key {
                    "office:date-value" => Data::DateTimeIso(attr),
                    "office:time-value" => Data::DurationIso(attr),
                    _ => Data::String(attr),
                };
                is_value_set = true;
            }
            "office:boolean-value" if !is_value_set => {
                let b = value == "TRUE" || value == "true";
                val = Data::Bool(b);
                is_value_set = true;
            }
            "office:value-type" => {
                if !is_value_set {
                    is_string = value == "string";
                }
                // Excel writes error cells with an "error" value type.
                is_error |= value == "error";
            }
            // LibreOffice writes error cells with a "string" value type and an
            // "error" extension value type.
            "calcext:value-type" => is_error |= value == "error",
            "table:formula" => {
                formula = decode_attr(value)?;
            }
            _ => (),
        }
    }
    if (!is_value_set && is_string) || (is_error && matches!(&val, Data::String(s) if s.is_empty()))
    {
        // If the value type is string and the office:string-value attribute
        // is not present, the element content defines the value. LibreOffice
        // also stores error text in the content with an empty string-value.
        let mut s = String::new();
        let mut first_paragraph = true;
        let mut cell_spaces = 0;
        let mut spaces_capped = false;
        loop {
            buf.clear();
            match reader.read_event_into(buf) {
                Ok(Event::Text(t)) => {
                    s.push_str(&t.xml10_content());
                }
                Ok(Event::GeneralRef(e)) => {
                    unescape_entity_to_buffer(&e, &mut s)?;
                }
                Ok(Event::End(e))
                    if e.name() == QName("table:table-cell")
                        || e.name() == QName("table:covered-table-cell") =>
                {
                    return Ok((string_or_error(s, is_error), formula, true));
                }
                Ok(Event::Start(e)) if e.name() == QName("office:annotation") => loop {
                    match reader.read_event_into(buf) {
                        Ok(Event::End(e)) if e.name() == QName("office:annotation") => {
                            break;
                        }
                        Err(e) => return Err(OdsError::Xml(e)),
                        Ok(Event::Eof) => return Err(OdsError::Eof("office:annotation")),
                        _ => (),
                    }
                },
                // Skip images and shapes that are anchored to the cell. Their
                // titles, descriptions and text aren't part of its value.
                Ok(Event::Start(e))
                    if e.name().as_ref().starts_with("draw:")
                        || e.name().as_ref().starts_with("dr3d:") =>
                {
                    reader.read_to_end_into(e.name(), &mut Vec::new())?;
                }
                Ok(Event::Start(e)) if e.name() == QName("text:p") => {
                    if first_paragraph {
                        first_paragraph = false;
                    } else {
                        s.push('\n');
                    }
                }
                Ok(Event::Start(e)) if e.name() == QName("text:s") => {
                    let count: i32 = match e.raw_attr("text:c")? {
                        Some(v) => decode_attr(v)?.parse()?,
                        None => 1,
                    };

                    // Cap the "text:c" spaces so that a large count can't exhaust memory.
                    let count = usize::try_from(count).unwrap_or(0);
                    let cap = count.min(MAX_CELL_SPACES - cell_spaces);
                    if count > cap && !spaces_capped {
                        spaces_capped = true;
                        warn!(
                            "ods space count capped ({count} -> {cap}, max spaces {MAX_CELL_SPACES})"
                        );
                    }

                    s.extend(std::iter::repeat_n(' ', cap));
                    cell_spaces += cap;
                }
                Ok(Event::Start(e)) if e.name() == QName("text:tab") => s.push('\t'),
                Ok(Event::Start(e)) if e.name() == QName("text:line-break") => s.push('\n'),
                Err(e) => return Err(OdsError::Xml(e)),
                Ok(Event::Eof) => return Err(OdsError::Eof("table:table-cell")),
                _ => (),
            }
        }
    } else {
        let val = match val {
            Data::String(s) => string_or_error(s, is_error),
            val => val,
        };
        Ok((val, formula, false))
    }
}

/// Returns the text of a cell as a string, or as an error value for an error
/// cell. ODS stores errors as the text that the application displays, which
/// can be in the language of the user, so text that isn't a known error value
/// is returned as `CellErrorType::Other`.
fn string_or_error(s: String, is_error: bool) -> Data {
    if is_error {
        Data::Error(s.parse().unwrap_or(CellErrorType::Other(s)))
    } else {
        Data::String(s)
    }
}

fn read_named_expressions<RS>(
    reader: &mut OdsReader<'_, RS>,
) -> Result<Vec<(String, String)>, OdsError>
where
    RS: Read + Seek,
{
    let mut defined_names = Vec::new();
    let mut buf = Vec::with_capacity(512);
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e))
                if e.name() == QName("table:named-range")
                    || e.name() == QName("table:named-expression") =>
            {
                let mut name = String::new();
                let mut formula = String::new();
                for attr in e.iter_raw_attrs() {
                    let (key, value) = attr?;
                    match key {
                        "table:name" => {
                            name = decode_attr(value)?;
                        }
                        "table:cell-range-address" | "table:expression" => {
                            formula = decode_attr(value)?;
                        }
                        _ => (),
                    }
                }
                defined_names.push((name, formula));
            }
            Ok(Event::End(e))
                if e.name() == QName("table:named-range")
                    || e.name() == QName("table:named-expression") => {}
            Ok(Event::End(e)) if e.name() == QName("table:named-expressions") => break,
            Err(e) => return Err(OdsError::Xml(e)),
            Ok(e) => {
                return Err(OdsError::Mismatch {
                    expected: "table:named-expressions",
                    found: format!("{e:?}"),
                });
            }
        }
    }
    Ok(defined_names)
}

/// Read the raw `meta.xml` part, if present.
///
/// The document properties don't affect the rest of the workbook, so a
/// missing, oversized or unreadable part is ignored rather than preventing
/// the workbook from being opened.
fn read_meta_xml<RS: Read + Seek>(zip: &mut ZipArchive<RS>) -> Option<Vec<u8>> {
    let mut f = match zip_entry_by_name(zip, "meta.xml") {
        Ok(f) => f,
        Err(ZipError::FileNotFound) => return None,
        Err(e) => {
            warn!("ignoring document properties, 'meta.xml' could not be read: {e}");
            return None;
        }
    };

    let mut buf = Vec::new();
    match f.by_ref().take(MAX_META_XML_SIZE + 1).read_to_end(&mut buf) {
        Ok(len) if len as u64 > MAX_META_XML_SIZE => {
            warn!(
                "ignoring document properties, 'meta.xml' is larger than {MAX_META_XML_SIZE} bytes"
            );
            None
        }
        Ok(_) => Some(buf),
        Err(e) => {
            warn!("ignoring document properties, 'meta.xml' could not be read: {e}");
            None
        }
    }
}

/// Read the document properties from the `meta.xml` part.
fn read_meta_properties(meta_xml: &[u8], props: &mut WorkbookProperties) -> Result<(), OdsError> {
    let mut reader = XmlReader::from_reader(meta_xml);
    let config = reader.config_mut();
    config.check_end_names = false;
    config.trim_text(false);
    config.check_comments = false;
    config.expand_empty_elements = true;

    let mut buf = Vec::with_capacity(256);
    let mut keywords = Vec::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) => {
                // ODF uses `dc:creator` for the last author of the document.
                let field = match e.name().as_ref() {
                    "meta:initial-creator" => &mut props.creator,
                    "dc:creator" => &mut props.last_modified_by,
                    "meta:creation-date" => &mut props.created,
                    "dc:date" => &mut props.modified,
                    "dc:title" => &mut props.title,
                    "dc:subject" => &mut props.subject,
                    "dc:description" => &mut props.description,
                    "meta:editing-cycles" => &mut props.revision,
                    "meta:generator" => &mut props.application,
                    "meta:keyword" => {
                        keywords.push(read_meta_text(&mut reader, &e)?);
                        continue;
                    }
                    "meta:user-defined" => {
                        if let Some(name) = e.raw_attr("meta:name")? {
                            let name = decode_attr(name)?;
                            let value = read_meta_text(&mut reader, &e)?;
                            props.custom_properties.insert(name, value);
                        }
                        continue;
                    }
                    _ => continue,
                };
                *field = Some(read_meta_text(&mut reader, &e)?);
            }
            Event::Eof => break,
            _ => (),
        }
    }

    if !keywords.is_empty() {
        props.keywords = Some(keywords.join(", "));
    }
    Ok(())
}

/// Read the text content of a `meta.xml` element.
fn read_meta_text(reader: &mut XmlReader<&[u8]>, start: &BytesStart) -> Result<String, OdsError> {
    let mut buf = Vec::new();
    let mut value = String::new();
    loop {
        buf.clear();
        match reader.read_event_into(&mut buf)? {
            Event::Text(t) => value.push_str(&t.xml10_content()),
            Event::GeneralRef(e) => unescape_entity_to_buffer(&e, &mut value)?,
            Event::End(end) if end.name() == start.name() => break,
            Event::Eof => return Err(OdsError::Eof("office:meta")),
            _ => (),
        }
    }
    Ok(value)
}

// Read pictures.
#[cfg(feature = "picture")]
#[allow(clippy::type_complexity)]
fn read_pictures<RS: Read + Seek>(
    zip: &mut ZipArchive<RS>,
) -> Result<Option<Vec<(String, Vec<u8>)>>, OdsError> {
    let mut pics = Vec::new();
    for i in 0..zip.len() {
        let mut zfile = zip_entry_by_index(zip, i)?;
        // Only the Pictures folder, not Thumbnails.
        let Some(ext) = picture_extension(zfile.name_raw(), b"Pictures") else {
            continue;
        };
        let mut buf: Vec<u8> = Vec::new();
        zfile.read_to_end(&mut buf)?;
        pics.push((ext.to_string(), buf));
    }
    if pics.is_empty() {
        Ok(None)
    } else {
        Ok(Some(pics))
    }
}

#[cfg(test)]
mod tests {
    use super::{
        check_repeated_string_bytes, get_range, OdsError, StringBytes, MAX_REPEATED_STRING_BYTES,
    };
    use crate::{CellErrorType, Data};

    #[test]
    fn test_ods_string_bytes() {
        // Test that StringBytes reports heap string lengths for all string-
        // holding Data variants and formulas, and zero for scalar values.
        assert_eq!(Data::String("hello".to_string()).string_bytes(), 5);
        assert_eq!(
            Data::DateTimeIso("2026-12-25".to_string()).string_bytes(),
            10
        );
        assert_eq!(Data::DurationIso("PT1H".to_string()).string_bytes(), 4);
        assert_eq!(
            Data::Error(CellErrorType::Other("#CUSTOM!".to_string())).string_bytes(),
            8
        );
        assert_eq!(Data::Error(CellErrorType::Div0).string_bytes(), 0);
        assert_eq!(Data::Float(1.5).string_bytes(), 0);
        assert_eq!(Data::Int(42).string_bytes(), 0);
        assert_eq!(Data::Bool(true).string_bytes(), 0);
        assert_eq!(Data::Empty.string_bytes(), 0);
        assert_eq!("=SUM(A1:A2)".to_string().string_bytes(), 11);
    }

    #[test]
    fn test_ods_repeated_string_bytes_boundary() {
        // Test that check_repeated_string_bytes allows values up to the limit
        // and rejects any addition that would exceed it. See issue #847.
        let mut total = MAX_REPEATED_STRING_BYTES - 10;
        assert!(check_repeated_string_bytes(&mut total, 10).is_ok());
        assert_eq!(total, MAX_REPEATED_STRING_BYTES);

        assert!(matches!(
            check_repeated_string_bytes(&mut total, 1),
            Err(OdsError::StringLimitExceeded {
                requested,
                max,
            }) if requested == MAX_REPEATED_STRING_BYTES + 1 && max == MAX_REPEATED_STRING_BYTES
        ));

        // Saturating arithmetic handles usize overflow cleanly.
        assert!(matches!(
            check_repeated_string_bytes(&mut total, usize::MAX),
            Err(OdsError::StringLimitExceeded {
                requested: usize::MAX,
                max: MAX_REPEATED_STRING_BYTES,
            })
        ));
    }

    #[test]
    fn test_ods_get_range_repeated_string_limit() {
        // Test that get_range enforces the repeated string limit for repeated
        // cell values and formulas without charging non-repeated rows. See
        // issue #847.
        let cells = vec![Data::String("abcde".to_string())];
        let cols = [0, 1];
        let mut repeated = MAX_REPEATED_STRING_BYTES - 10;

        // Three repeats add two extra copies (10 bytes), reaching the limit.
        let range = get_range(cells, &cols, &[3], &mut repeated).unwrap();
        assert_eq!(repeated, MAX_REPEATED_STRING_BYTES);
        assert_eq!(range.height(), 3);
        assert_eq!(range.width(), 1);
        assert_eq!(
            range.get_value((2, 0)),
            Some(&Data::String("abcde".to_string()))
        );

        // A non-repeated row adds zero repeated bytes and still succeeds.
        let single = vec![Data::String("non-repeated".to_string())];
        let range = get_range(single, &cols, &[1], &mut repeated).unwrap();
        assert_eq!(
            range.get_value((0, 0)),
            Some(&Data::String("non-repeated".to_string()))
        );

        // Repeating a row by one more copy exceeds the limit.
        let over = vec![Data::String("a".to_string())];
        assert!(matches!(
            get_range(over, &cols, &[2], &mut repeated),
            Err(OdsError::StringLimitExceeded { .. })
        ));

        // Repeated formulas are subject to the same limit.
        let formulas = vec!["=A1".to_string()];
        assert!(matches!(
            get_range(formulas, &cols, &[2], &mut repeated),
            Err(OdsError::StringLimitExceeded { .. })
        ));
    }

    #[test]
    fn test_ods_get_range_short_and_long_rows() {
        // Test that get_range pads rows shorter than col_max and trims rows
        // wider than col_max for both single and repeated rows.
        let cells = vec![
            Data::Empty,
            Data::String("b1".to_string()),
            Data::Empty,
            Data::Empty,
            Data::String("a2".to_string()),
            Data::Empty,
            Data::String("c2".to_string()),
            Data::String("a3".to_string()),
        ];
        let cols = [0, 4, 7, 8];
        let mut repeated = 0;

        let range = get_range(cells, &cols, &[2, 1, 2], &mut repeated).unwrap();
        assert_eq!(repeated, 4);
        assert_eq!(range.start(), Some((0, 0)));
        assert_eq!(range.end(), Some((4, 2)));
        assert_eq!(range.get_value((0, 0)), Some(&Data::Empty));
        assert_eq!(
            range.get_value((0, 1)),
            Some(&Data::String("b1".to_string()))
        );
        assert_eq!(range.get_value((0, 2)), Some(&Data::Empty));
        assert_eq!(
            range.get_value((1, 1)),
            Some(&Data::String("b1".to_string()))
        );
        assert_eq!(
            range.get_value((2, 0)),
            Some(&Data::String("a2".to_string()))
        );
        assert_eq!(
            range.get_value((2, 2)),
            Some(&Data::String("c2".to_string()))
        );
        assert_eq!(
            range.get_value((3, 0)),
            Some(&Data::String("a3".to_string()))
        );
        assert_eq!(range.get_value((3, 1)), Some(&Data::Empty));
        assert_eq!(range.get_value((3, 2)), Some(&Data::Empty));
        assert_eq!(
            range.get_value((4, 0)),
            Some(&Data::String("a3".to_string()))
        );
        assert_eq!(range.get_value((4, 2)), Some(&Data::Empty));
    }
}
