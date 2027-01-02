// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

use std::cmp::min;
use std::collections::{BTreeMap, HashMap};
use std::fmt::{self, Write};
use std::io::{Read, Seek};

use cfb::CompoundFile;
use log::debug;

use crate::cfb::{CfbError, XlsEncoding};
use crate::formats::{
    builtin_format_by_code, detect_custom_number_format, format_excel_f64, format_excel_i64,
    CellFormat,
};
#[cfg(feature = "picture")]
use crate::utils::read_usize;
use crate::utils::{
    check_token_len, escape_formula_string, push_cell_ref, push_column, quote_external_sheet_name,
    quote_sheet_name, read_f64, read_i16, read_i32, read_u16, read_u32, SharedFormulaIndex,
    TokenLenError, COL_RELATIVE, ROW_RELATIVE,
};
use crate::vba::VbaProject;
use crate::{
    oleps, sparse_len, Cell, CellErrorType, Data, Dimensions, HeaderRow, Metadata, Range, Reader,
    Sheet, SheetType, SheetVisible, WorkbookProperties, MAX_CELLS,
};

/// An enum for XLS specific errors.
#[derive(Debug)]
#[non_exhaustive]
pub enum XlsError {
    /// A wrapper for a variety of [`std::io::Error`] errors such as file
    /// permissions when reading a file. This can be caused by a non-existent
    /// file or parent directory or, commonly on Windows, if the file is already
    /// open in Excel.
    Io(std::io::Error),

    /// An error when reading the compound file container of an XLS file or a
    /// VBA project.
    Cfb(crate::cfb::CfbError),

    /// A general error when reading a VBA project from the file.
    Vba(crate::vba::VbaError),

    /// Invalid formula, the stack is too short.
    StackLen,

    /// Unrecognized value for a data type.
    Unrecognized {
        /// The data type.
        typ: &'static str,

        /// The value found.
        val: u8,
    },

    /// Workbook is password protected.
    Password,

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

    /// Continue record is too short.
    ContinueRecordTooShort,

    /// Unexpected end of stream.
    EoStream(&'static str),

    /// Invalid formula.
    InvalidFormula {
        /// The stack size.
        stack_size: usize,
    },

    /// Unsupported function index in a formula.
    IfTab(usize),

    /// Unsupported extended token in a formula.
    Etpg(u8),

    /// No VBA project found.
    NoVba,

    /// Invalid OfficeArt record.
    #[cfg(feature = "picture")]
    #[cfg_attr(docsrs, doc(cfg(feature = "picture")))]
    Art(&'static str),

    /// Specified worksheet was not found.
    WorksheetNotFound(String),

    /// File exceeds maximum cell count.
    CellLimitExceeded {
        /// Number of cells requested.
        requested: usize,

        /// Maximum allowed cells.
        max: usize,
    },

    /// Decoded formula text exceeds maximum byte count.
    FormulaLimitExceeded {
        /// Number of formula bytes requested.
        requested: usize,

        /// Maximum allowed formula bytes.
        max: usize,
    },
}

from_err!(std::io::Error, XlsError, Io);
from_err!(crate::cfb::CfbError, XlsError, Cfb);
from_err!(crate::vba::VbaError, XlsError, Vba);

impl From<crate::CellLimitExceeded> for XlsError {
    fn from(e: crate::CellLimitExceeded) -> Self {
        XlsError::CellLimitExceeded {
            requested: e.requested,
            max: e.max,
        }
    }
}

impl From<TokenLenError> for XlsError {
    fn from(e: TokenLenError) -> Self {
        XlsError::Len {
            typ: e.typ,
            expected: e.expected,
            found: e.found,
        }
    }
}

impl std::fmt::Display for XlsError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            XlsError::CellLimitExceeded { requested, max } => {
                write!(
                    f,
                    "Cell limit exceeded ({requested} cells requested, max {max})"
                )
            }
            XlsError::FormulaLimitExceeded { requested, max } => {
                write!(
                    f,
                    "Formula limit exceeded ({requested} bytes requested, max {max})"
                )
            }
            XlsError::Io(e) => write!(f, "I/O error: {e}"),
            XlsError::Cfb(e) => write!(f, "Cfb error: {e}"),
            XlsError::Vba(e) => write!(f, "Vba error: {e}"),
            XlsError::StackLen => write!(f, "Invalid stack length"),
            XlsError::Unrecognized { typ, val } => write!(f, "Unrecognized {typ}: 0x{val:0X}"),
            XlsError::Password => write!(f, "Workbook is password protected"),
            XlsError::Len {
                expected,
                found,
                typ,
            } => write!(
                f,
                "Invalid {typ} length, expected at least {expected}, found {found}",
            ),
            XlsError::ContinueRecordTooShort => write!(
                f,
                "Continued record too short while reading extended string"
            ),
            XlsError::EoStream(s) => write!(f, "End of stream '{s}'"),
            XlsError::InvalidFormula { stack_size } => {
                write!(f, "Invalid formula (stack size: {stack_size})")
            }
            XlsError::IfTab(iftab) => write!(f, "Invalid iftab {iftab:X}"),
            XlsError::Etpg(etpg) => write!(f, "Invalid etpg {etpg:X}"),
            XlsError::NoVba => write!(f, "No VBA project"),
            #[cfg(feature = "picture")]
            XlsError::Art(s) => write!(f, "Invalid art record '{s}'"),
            XlsError::WorksheetNotFound(name) => write!(f, "Worksheet '{name}' not found"),
        }
    }
}

impl std::error::Error for XlsError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            XlsError::Io(e) => Some(e),
            XlsError::Cfb(e) => Some(e),
            XlsError::Vba(e) => Some(e),
            _ => None,
        }
    }
}

// Map an error from the cfb crate. A malformed container is a Cfb error, a
// genuine I/O failure stays an I/O error.
fn cfb_err(e: std::io::Error) -> XlsError {
    match CfbError::from_crate(e) {
        Ok(cfb) => XlsError::Cfb(cfb),
        Err(io) => XlsError::Io(io),
    }
}

/// Default maximum total bytes of decoded formula text in a workbook, used by
/// [`XlsOptions::max_formula_bytes`].
pub const MAX_FORMULA_BYTES: usize = 256 * 1024 * 1024;

/// Options to perform specialized parsing.
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct XlsOptions {
    /// Force a spreadsheet to be interpreted using a particular code page.
    ///
    /// XLS files can contain [code page] identifiers. If this identifier is missing or incorrect,
    /// strings in the parsed spreadsheet may be decoded incorrectly. Setting this field causes
    /// `calamine::Xls` to interpret strings using the specified code page, which may allow such
    /// spreadsheets to be decoded properly.
    ///
    /// [code page]: https://docs.microsoft.com/en-us/windows/win32/intl/code-page-identifiers
    pub force_codepage: Option<u16>,

    /// Row to use as header
    pub header_row: HeaderRow,

    /// Maximum number of cells in the worksheet and formula ranges of all the
    /// sheets, including empty cells in each range.
    ///
    /// All the sheets are read when the workbook is opened, so a small file
    /// with cells far apart on several sheets can use a lot of memory. Setting
    /// this field limits the total number of cells that are read. Opening a
    /// workbook with more cells returns [`XlsError::CellLimitExceeded`].
    ///
    /// Defaults to [`MAX_CELLS`].
    pub max_cells: usize,

    /// Maximum total bytes of decoded formula text in the workbook.
    ///
    /// Formulas are read when the workbook is opened, so a workbook with many
    /// formula cells can use a lot of memory. Setting this field limits the
    /// total length of the formula text of the defined names and the cells,
    /// including shared and array formulas that are expanded for each cell.
    /// Opening a workbook with more formula text returns
    /// [`XlsError::FormulaLimitExceeded`].
    ///
    /// Defaults to [`MAX_FORMULA_BYTES`].
    pub max_formula_bytes: usize,
}

impl Default for XlsOptions {
    fn default() -> Self {
        XlsOptions {
            force_codepage: None,
            header_row: HeaderRow::default(),
            max_cells: MAX_CELLS,
            max_formula_bytes: MAX_FORMULA_BYTES,
        }
    }
}

struct SheetData {
    range: Range<Data>,
    formula: Range<String>,
    merge_cells: Vec<Dimensions>,
}

/// A struct representing an old xls format file (CFB)
pub struct Xls<RS> {
    sheets: BTreeMap<String, SheetData>,
    metadata: Metadata,
    reader: RS,
    has_vba: bool,
    options: XlsOptions,
    formats: Vec<CellFormat>,
    is_1904: bool,
    #[cfg(feature = "picture")]
    pictures: Option<Vec<(String, Vec<u8>)>>,
}

impl<RS: Read + Seek> Xls<RS> {
    /// Creates a new instance using `Options` to inform parsing.
    ///
    /// ```
    /// use calamine::{Xls,XlsOptions};
    /// # use std::io::Cursor;
    /// # const BYTES: &[u8] = b"";
    ///
    /// # fn run() -> Result<Xls<Cursor<&'static [u8]>>, calamine::XlsError> {
    /// # let reader = std::io::Cursor::new(BYTES);
    /// let mut options = XlsOptions::default();
    /// // ...set options...
    /// let workbook = Xls::new_with_options(reader, options)?;
    /// # Ok(workbook) }
    /// # fn main() { assert!(run().is_err()); }
    /// ```
    pub fn new_with_options(mut reader: RS, options: XlsOptions) -> Result<Self, XlsError> {
        // Scope the CFB operations so we can recover the reader for the VBA parsing.
        let (stream_buf, has_vba) = {
            let mut cfb = CompoundFile::open(&mut reader).map_err(cfb_err)?;

            // Check for the workbook stream in the compound file. This must
            // exist for a valid xls file and can be named "Workbook" or "Book"
            // (case-insensitive) depending on the file version. It is also
            // possible that some files have both streams.
            let mut workbook_stream = match cfb
                .open_stream("Workbook")
                .or_else(|_| cfb.open_stream("Book"))
            {
                Ok(stream) => stream,
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => {
                    return Err(CfbError::StreamNotFound("Workbook".to_string()).into())
                }
                Err(e) => return Err(cfb_err(e)),
            };

            // Read the workbook stream data
            let mut stream_buf = vec![];
            workbook_stream
                .read_to_end(&mut stream_buf)
                .map_err(cfb_err)?;

            // Also check for VBA project stream.
            let has_vba = cfb.is_stream("/_VBA_PROJECT_CUR/VBA/dir");

            (stream_buf, has_vba)
        };

        debug!("cfb loaded");

        // Create the new Xls instance.
        let mut xls = Xls {
            sheets: BTreeMap::new(),
            reader,
            has_vba,
            metadata: Metadata::default(),
            options,
            is_1904: false,
            formats: Vec::new(),
            #[cfg(feature = "picture")]
            pictures: None,
        };

        // Parse the workbook stream. The VBA project, if any, is left until
        // `vba_project()` asks for it.
        xls.parse_workbook(&stream_buf)?;

        debug!("xls parsed");

        Ok(xls)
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
    pub fn workbook_properties(&mut self) -> Result<WorkbookProperties, XlsError> {
        let mut props = WorkbookProperties::default();

        // The compound file is reopened on demand, as for the VBA project,
        // since `Xls` only keeps the reader.
        let mut cfb = CompoundFile::open(&mut self.reader).map_err(cfb_err)?;

        if cfb.is_stream("\u{5}SummaryInformation") {
            let mut stream = Vec::new();
            cfb.open_stream("\u{5}SummaryInformation")
                .map_err(cfb_err)?
                .read_to_end(&mut stream)
                .map_err(cfb_err)?;
            oleps::read_summary_information(&stream, &mut props);
        }

        if cfb.is_stream("\u{5}DocumentSummaryInformation") {
            let mut stream = Vec::new();
            cfb.open_stream("\u{5}DocumentSummaryInformation")
                .map_err(cfb_err)?
                .read_to_end(&mut stream)
                .map_err(cfb_err)?;
            oleps::read_doc_summary_information(&stream, &mut props);
        }

        Ok(props)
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
    /// Note: unlike the equivalent [`crate::Xlsx`] method, this method takes
    /// `&self` because XLS data is fully parsed at construction time and held
    /// in memory.
    ///
    /// # Parameters
    ///
    /// - `name`: The name of the worksheet.
    ///
    /// # Errors
    ///
    /// - [`XlsError::WorksheetNotFound`] if no worksheet with the given name
    ///   exists.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Error, Reader, Xls};
    ///
    /// fn main() -> Result<(), Error> {
    ///     let path = "tests/merge_cells.xls";
    ///
    ///     // Open the workbook.
    ///     let workbook: Xls<_> = open_workbook(path)?;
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
    /// Dimensions { start: (0, 0), end: (0, 1) }
    /// Dimensions { start: (1, 0), end: (3, 0) }
    /// Dimensions { start: (1, 1), end: (3, 3) }
    /// ```
    ///
    pub fn merge_cells_by_sheet_name(&self, name: &str) -> Result<Vec<Dimensions>, XlsError> {
        self.sheets
            .get(name)
            .map(|r| r.merge_cells.clone())
            .ok_or_else(|| XlsError::WorksheetNotFound(name.into()))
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
    /// Note: unlike the equivalent [`crate::Xlsx`] method, this method takes
    /// `&self` because XLS data is fully parsed at construction time and held
    /// in memory.
    ///
    /// # Parameters
    ///
    /// - `id`: The zero-based index of the worksheet.
    ///
    /// # Errors
    ///
    /// - [`XlsError::WorksheetNotFound`] if `id` is out of range.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Error, Xls};
    ///
    /// fn main() -> Result<(), Error> {
    ///     let path = "tests/merge_cells.xls";
    ///
    ///     // Open the workbook.
    ///     let workbook: Xls<_> = open_workbook(path)?;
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
    pub fn merge_cells_by_sheet_id(&self, id: usize) -> Result<Vec<Dimensions>, XlsError> {
        let name = self
            .metadata()
            .sheets
            .get(id)
            .map(|sheet| sheet.name.clone())
            .ok_or_else(|| XlsError::WorksheetNotFound(format!("Sheet index {id} out of range")))?;

        self.merge_cells_by_sheet_name(&name)
    }

    /// Check if the workbook uses the 1904 date system.
    ///
    /// Returns `true` if the workbook uses the 1904 date epoch (used by some older
    /// Mac versions of Excel), or `false` if it uses the standard 1900 date epoch.
    ///
    /// # Examples
    ///
    /// ```
    /// use calamine::{open_workbook, Error, Xls};
    ///
    /// fn main() -> Result<(), Error> {
    ///     let workbook: Xls<_> = open_workbook("tests/date_1904.xls")?;
    ///     let is_1904 = workbook.has_1904_epoch();
    ///     println!("Uses 1904 date system: {}", is_1904);
    ///     Ok(())
    /// }
    /// ```
    pub fn has_1904_epoch(&self) -> bool {
        self.is_1904
    }
}

impl<RS: Read + Seek> Reader<RS> for Xls<RS> {
    type Error = XlsError;

    fn new(reader: RS) -> Result<Self, XlsError> {
        Self::new_with_options(reader, XlsOptions::default())
    }

    fn with_header_row(&mut self, header_row: HeaderRow) -> &mut Self {
        self.options.header_row = header_row;
        self
    }

    fn vba_project(&mut self) -> Result<Option<VbaProject>, XlsError> {
        if !self.has_vba {
            return Ok(None);
        }
        let vba = VbaProject::new(&mut self.reader)?;
        Ok(Some(vba))
    }

    /// Parses Workbook stream, no need for the relationships variable
    fn metadata(&self) -> &Metadata {
        &self.metadata
    }

    fn worksheet_range(&mut self, name: &str) -> Result<Range<Data>, XlsError> {
        let sheet = self
            .sheets
            .get(name)
            .map(|r| r.range.clone())
            .ok_or_else(|| XlsError::WorksheetNotFound(name.into()))?;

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
                let range = self.sheets.get(&sheet.name)?.range.clone();
                Some((sheet.name.clone(), range))
            })
            .collect()
    }

    fn worksheet_formula(&mut self, name: &str) -> Result<Range<String>, XlsError> {
        self.sheets
            .get(name)
            .ok_or_else(|| XlsError::WorksheetNotFound(name.into()))
            .map(|r| r.formula.clone())
    }

    #[cfg(feature = "picture")]
    fn pictures(&self) -> Option<Vec<(String, Vec<u8>)>> {
        self.pictures.to_owned()
    }
}

/// The zero-based `(row, col)` of a cell.
type CellPos = (u32, u32);

#[derive(Debug, Clone, Copy)]
struct Xti {
    isup_book: u16,
    itab_first: i16,
    _itab_last: i16,
}

/// A `SupBook` record: the workbook that the sheets of an [`Xti`] are in.
#[derive(Debug)]
enum SupBook {
    /// This workbook, or the same sheet of it.
    Internal,

    /// An add-in or an unused link, which have no sheets.
    NoSheets,

    /// Another workbook, with its sheet names. A name that is too long is
    /// `None`.
    External(Vec<Option<String>>),
}

impl<RS: Read + Seek> Xls<RS> {
    fn parse_workbook(&mut self, stream: &[u8]) -> Result<(), XlsError> {
        let mut sheet_names = Vec::new();
        let mut strings = Vec::new();
        let mut raw_defined_names = Vec::new();
        let mut xtis = Vec::new();
        let mut sup_books = Vec::new();
        let mut formats = BTreeMap::new();
        let mut xfs = Vec::new();
        let mut biff = Biff::Biff8; // Binary Interchange File Format (BIFF) version
        let codepage = self.options.force_codepage.unwrap_or(1200);
        let mut encoding = XlsEncoding::from_codepage(codepage)?;
        #[cfg(feature = "picture")]
        let mut draw_group: Vec<u8> = Vec::new();
        {
            let wb = &stream;
            let records = RecordIter { stream: wb };
            for record in records {
                // Record docs/specs -
                // https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/6fba0383-0d7a-4c7a-afe9-642ff70cbd36
                let mut r = record?;
                match r.typ {
                    // FilePass (MS-XLS 2.4.117)
                    0x002F => {
                        r.need_len(2, "FilePass")?;
                        if read_u16(r.data) != 0 {
                            return Err(XlsError::Password);
                        }
                    }
                    // CodePage (MS-XLS 2.4.52)
                    0x0042 if self.options.force_codepage.is_none() => {
                        r.need_len(2, "CodePage")?;
                        encoding = XlsEncoding::from_codepage(read_u16(r.data))?;
                    }
                    // RRTabId (MS-XLS 2.4.241)
                    0x013D => {
                        let sheet_len = r.data.len() / 2;
                        sheet_names.reserve(sheet_len);
                        self.metadata.sheets.reserve(sheet_len);
                    }
                    // DateMode (MS-XLS 2.4.77)
                    0x0022 => {
                        r.need_len(2, "DateMode")?;
                        if read_u16(r.data) == 1 {
                            self.is_1904 = true;
                        }
                    }
                    // Format (MS-XLS 2.4.126)
                    0x041E => match parse_format(&mut r, &encoding, biff) {
                        Ok((idx, format)) => {
                            formats.insert(idx, format);
                        }
                        Err(e) => log::warn!("{e}"),
                    },
                    // XF (MS-XLS 2.4.353)
                    0x00E0 => {
                        xfs.push(parse_xf(&r)?);
                    }
                    // BoundSheet8 (MS-XLS 2.4.28)
                    0x0085 => {
                        let (pos, sheet) = parse_sheet_metadata(&mut r, &encoding, biff)?;
                        self.metadata.sheets.push(sheet.clone());
                        sheet_names.push((pos, sheet.name));
                    }
                    // BOF (MS-XLS 2.4.21)
                    0x0809 => {
                        let bof = parse_bof(&mut r)?;
                        biff = bof.biff;
                    }
                    // Lbl (MS-XLS 2.4.150)
                    0x0018 => raw_defined_names.push(parse_lbl(&r, &encoding, biff)?),
                    // ExternSheet (MS-XLS 2.4.106)
                    0x0017 => {
                        r.need_len(2, "ExternSheet")?;
                        xtis.extend(parse_extern_sheet(&r, biff));
                    }
                    // SupBook (MS-XLS 2.4.271)
                    0x01AE => sup_books.push(parse_sup_book(&r, &encoding)?),
                    // SST (MS-XLS 2.4.265)
                    0x00FC => strings = parse_sst(&mut r, &encoding)?,
                    #[cfg(feature = "picture")]
                    // MsoDrawingGroup (MS-XLS 2.4.171)
                    0x00EB => {
                        draw_group.extend(r.data);
                        draw_group.extend(r.cont.iter().flat_map(|v| *v));
                    }
                    // EOF (MS-XLS 2.4.103)
                    0x000A => break,
                    _ => (),
                }
            }
        }

        // Before BIFF8, formula tokens embed sheet indices directly (itabFirst),
        // so create identity-mapped XTI entries to reuse the BIFF8 lookup code.
        if matches!(biff, Biff::Biff2 | Biff::Biff3 | Biff::Biff4 | Biff::Biff5) && xtis.is_empty()
        {
            xtis = (0..sheet_names.len())
                .map(|i| Xti {
                    isup_book: 0,
                    itab_first: i as i16,
                    _itab_last: i as i16,
                })
                .collect();
        }
        self.formats = xfs
            .into_iter()
            .map(|fmt| match formats.get(&fmt) {
                Some(s) => *s,
                _ => builtin_format_by_code(fmt),
            })
            .collect();

        debug!("formats: {:?}", self.formats);

        // The name of the sheet that each XTI refers to, as in a formula.
        let xti_sheets = xtis
            .iter()
            .map(|xti| xti_sheet_name(xti, &sup_books, &sheet_names))
            .collect::<Vec<_>>();

        // The formula text of the defined names and of the cells of all the
        // sheets counts towards max_formula_bytes.
        let mut total_formula_bytes = 0usize;

        // All the names are collected before their formulas are decoded, so a
        // formula can refer to a name that is defined after it.
        let mut defined_names: Vec<(String, String)> = raw_defined_names
            .iter()
            .map(|(name, _)| (name.clone(), String::new()))
            .collect();
        for (i, (_, rgce)) in raw_defined_names.iter().enumerate() {
            let formula =
                parse_defined_name_formula(rgce, &xti_sheets, &defined_names, &encoding, biff)?;
            check_formula_bytes(
                &mut total_formula_bytes,
                formula.len(),
                self.options.max_formula_bytes,
            )?;
            defined_names[i].1 = formula;
        }

        debug!("defined_names: {defined_names:?}");

        let mut sheets = BTreeMap::new();
        let mut total_cells = 0usize;
        for (pos, name) in sheet_names {
            // The sheet offset comes from the file and can point past the end
            // of the workbook stream.
            let sh = stream
                .get(pos..)
                .ok_or(XlsError::EoStream("BoundSheet8:lbPlyPos"))?;
            let records = RecordIter { stream: sh };
            let mut cells = Vec::new();
            let mut formulas = Vec::new();
            let mut fmla_pos = (0, 0);
            let mut merge_cells = Vec::new();
            // Nested substreams (embedded charts) carry cell-like records; skip them.
            // The first BOF belongs to the worksheet itself.
            let mut seen_sheet_bof = false;
            let mut substream_depth = 0usize;
            // Shared and array formulas, and the cells awaiting them.
            let mut shared_formulas: Vec<(Dimensions, Vec<u8>)> = Vec::new();
            let mut shared_formula_cells: Vec<(usize, CellPos, Option<CellPos>)> = Vec::new();
            // The index of each shared formula by the cell it follows, which is
            // the cell that the PtgExp tokens refer to.
            let mut shared_formula_index_by_cell: HashMap<CellPos, usize> = HashMap::new();
            for record in records {
                let mut r = record?;
                if substream_depth > 0 {
                    match r.typ {
                        0x0809 => substream_depth += 1,
                        0x000A => substream_depth -= 1,
                        _ => (),
                    }
                    continue;
                }
                match r.typ {
                    // BOF of a nested substream (embedded chart, macro sheet, ...)
                    0x0809 => {
                        if seen_sheet_bof {
                            substream_depth += 1;
                        } else {
                            seen_sheet_bof = true;
                        }
                    }
                    // 512: Dimensions
                    0x0200 => {
                        let dimensions = parse_dimensions(r.data)?;
                        cells.reserve(dimensions.len().min(8192) as usize);
                    }
                    //0x0201 => cells.push(parse_blank(r.data)?), // 513: Blank
                    0x0203 => cells.push(parse_number(r.data, &self.formats, self.is_1904)?), // 515: Number
                    0x0204 => cells.push(parse_label(r.data, &encoding, biff)?), // 516: Label [MS-XLS 2.4.148]
                    0x00D6 => cells.push(parse_label(r.data, &encoding, biff)?), // RString
                    0x0205 => cells.push(parse_bool_err(r.data)?),               // 517: BoolErr
                    0x0207 => {
                        // 519 String (formula value)
                        let val = Data::String(parse_formula_string(&mut r, &encoding, biff)?);
                        cells.push(Cell::new(fmla_pos, val));
                    }
                    0x027E => cells.push(parse_rk(r.data, &self.formats, self.is_1904)?), // 638: Rk
                    0x00FD => cells.extend(parse_label_sst(r.data, &strings)?), // LabelSst
                    0x00BD => parse_mul_rk(r.data, &mut cells, &self.formats, self.is_1904)?, // 189: MulRk
                    0x00E5 => parse_merge_cells(r.data, &mut merge_cells)?, // 229: Merge Cells
                    0x000A => break,                                        // 10: EOF,
                    // Some writers use the BIFF3 (0x0206) or BIFF4 (0x0406) number
                    // of the record, with the BIFF8 layout.
                    0x0006 | 0x0206 | 0x0406 => {
                        // 6: Formula
                        if r.data.len() < 20 {
                            return Err(XlsError::Len {
                                expected: 20,
                                found: r.data.len(),
                                typ: "Formula",
                            });
                        }
                        let row = read_u16(r.data);
                        let col = read_u16(&r.data[2..]);
                        let format = self.formats.get(read_u16(&r.data[4..]) as usize);
                        fmla_pos = (row as u32, col as u32);
                        if let Some(val) =
                            parse_formula_value(&r.data[6..14], format, self.is_1904)?
                        {
                            // If the value is a string
                            // it will appear in 0x0207 record coming next
                            cells.push(Cell::new(fmla_pos, val));
                        }
                        if is_shared_formula_cell(&r.data[20..]) {
                            // The tokens are in a ShrFmla or Array record that
                            // follows the first cell of the range. Add an empty
                            // placeholder and fill it in after all the records
                            // are read.
                            shared_formula_cells.push((
                                formulas.len(),
                                fmla_pos,
                                ptg_exp_cell(&r.data[20..]),
                            ));
                            formulas.push(Cell::new(fmla_pos, String::new()));
                        } else {
                            let fmla = parse_formula(
                                &r.data[20..],
                                &xti_sheets,
                                &defined_names,
                                &encoding,
                                biff,
                                fmla_pos,
                            )
                            .unwrap_or_else(|e| {
                                debug!("{e}");
                                format!(
                                    "Unrecognised formula \
                                     for cell ({row}, {col}): {e:?}"
                                )
                            });
                            check_formula_bytes(
                                &mut total_formula_bytes,
                                fmla.len(),
                                self.options.max_formula_bytes,
                            )?;
                            formulas.push(Cell::new(fmla_pos, fmla));
                        }
                    }
                    0x04BC | 0x0221 => {
                        // ShrFmla or Array.
                        // A ShrFmla record is refU(6) unused(1) cUse(1) and an
                        // Array record is refU(6) flags(2) chn(4), followed by
                        // the formula.
                        let offset = if r.typ == 0x04BC { 8 } else { 12 };
                        if let Some(shared_formula) = parse_shared_formula(r.data, offset) {
                            shared_formula_index_by_cell.insert(fmla_pos, shared_formulas.len());
                            shared_formulas.push(shared_formula);
                        }
                    }
                    _ => (),
                }
            }

            // A shared or array formula is stored once, over a range, and each
            // cell in that range carries only a PtgExp back-reference. Decode
            // the shared formula separately for every cell, anchored at that
            // cell's own position, so each row gets its own references.
            //
            // The ranges can overlap, so the shared formula is the one that the
            // PtgExp refers to. The range is only used if there isn't one.
            let shared_formula_index =
                SharedFormulaIndex::new(shared_formulas.iter().map(|(range, _)| range));
            for (index, pos, exp) in shared_formula_cells {
                let Some(shared_index) = exp
                    .and_then(|cell| shared_formula_index_by_cell.get(&cell).copied())
                    .or_else(|| shared_formula_index.find(pos))
                else {
                    continue;
                };
                match parse_formula(
                    &shared_formulas[shared_index].1,
                    &xti_sheets,
                    &defined_names,
                    &encoding,
                    biff,
                    pos,
                ) {
                    Ok(f) => {
                        check_formula_bytes(
                            &mut total_formula_bytes,
                            f.len(),
                            self.options.max_formula_bytes,
                        )?;
                        formulas[index] = Cell::new(pos, f);
                    }
                    Err(e) => debug!("{e}"),
                }
            }

            // Check the cells of all the sheets so far against the limit
            // before allocating this sheet's ranges.
            total_cells = total_cells
                .saturating_add(sparse_len(&cells))
                .saturating_add(sparse_len(&formulas));
            if total_cells > self.options.max_cells {
                return Err(XlsError::CellLimitExceeded {
                    requested: total_cells,
                    max: self.options.max_cells,
                });
            }

            let range = Range::from_sparse(cells)?;
            let formula = Range::from_sparse(formulas)?;
            sheets.insert(
                name,
                SheetData {
                    range,
                    formula,
                    merge_cells,
                },
            );
        }

        self.sheets = sheets;
        self.metadata.names = defined_names;

        #[cfg(feature = "picture")]
        if !draw_group.is_empty() {
            let pics = parse_pictures(&draw_group)?;
            if !pics.is_empty() {
                self.pictures = Some(pics);
            }
        }

        Ok(())
    }
}

/// Add `len` to the running total of decoded formula bytes and return an error
/// if the total is over `max`.
fn check_formula_bytes(total: &mut usize, len: usize, max: usize) -> Result<(), XlsError> {
    *total = total.saturating_add(len);
    if *total > max {
        return Err(XlsError::FormulaLimitExceeded {
            requested: *total,
            max,
        });
    }
    Ok(())
}

/// <https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/4d6a3d1e-d7c5-405f-bbae-d01e9cb79366>
struct Bof {
    /// Binary Interchange File Format
    biff: Biff,
}

/// <https://www.loc.gov/preservation/digital/formats/fdd/fdd000510.shtml#notes>
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Biff {
    Biff2,
    Biff3,
    Biff4,
    Biff5,
    Biff8,
    // Used by MS-XLSB Workbook(2.1.7.61) or Worksheet(2.1.7.61) which are not supported yet.
    // Biff12,
}

/// BOF [MS-XLS] 2.4.21
fn parse_bof(r: &mut Record<'_>) -> Result<Bof, XlsError> {
    r.need_len(2, "BOF")?;
    let mut dt = 0;
    let biff_version = read_u16(&r.data[..2]);

    if r.data.len() >= 4 {
        dt = read_u16(&r.data[2..]);
    }

    let biff = match biff_version {
        0x0200 | 0x0002 | 0x0007 => Biff::Biff2,
        0x0300 => Biff::Biff3,
        0x0400 => Biff::Biff4,
        0x0500 => Biff::Biff5,
        0x0600 => Biff::Biff8,
        0 => {
            if dt == 0x1000 {
                Biff::Biff5
            } else {
                Biff::Biff8
            }
        }
        _ => Biff::Biff8,
    };

    Ok(Bof { biff })
}

/// `BoundSheet8` [MS-XLS 2.4.28]
fn parse_sheet_metadata(
    r: &mut Record<'_>,
    encoding: &XlsEncoding,
    biff: Biff,
) -> Result<(usize, Sheet), XlsError> {
    r.need_len(6, "BoundSheet8")?;
    let pos = read_u32(r.data) as usize;
    let visible = match r.data[4] & 0b0011_1111 {
        0x00 => SheetVisible::Visible,
        0x01 => SheetVisible::Hidden,
        0x02 => SheetVisible::VeryHidden,
        e => {
            return Err(XlsError::Unrecognized {
                typ: "BoundSheet8:hsState",
                val: e,
            });
        }
    };
    let typ = match r.data[5] {
        0x00 => SheetType::WorkSheet,
        0x01 => SheetType::MacroSheet,
        0x02 => SheetType::ChartSheet,
        0x06 => SheetType::Vba,
        e => {
            return Err(XlsError::Unrecognized {
                typ: "BoundSheet8:dt",
                val: e,
            });
        }
    };
    r.data = &r.data[6..];
    let mut name = parse_short_string(r, encoding, biff)?;
    name.retain(|c| c != '\0');
    Ok((pos, Sheet { name, typ, visible }))
}

fn parse_lbl<'a>(
    r: &Record<'a>,
    encoding: &XlsEncoding,
    biff: Biff,
) -> Result<(String, &'a [u8]), XlsError> {
    if r.data.len() < 14 {
        return Err(XlsError::Len {
            typ: "Lbl",
            expected: 14,
            found: r.data.len(),
        });
    }
    let cch = r.data[3] as usize;
    let cce = read_u16(&r.data[4..]) as usize;
    let mut name = String::with_capacity(cch);
    let name_len = match biff {
        Biff::Biff2 | Biff::Biff3 | Biff::Biff4 | Biff::Biff5 => {
            // BIFF5 and earlier: plain byte string, no flags byte
            encoding.decode_to(&r.data[14..], cch, &mut name, None).1
        }
        Biff::Biff8 => read_unicode_string_no_cch(encoding, &r.data[14..], cch, &mut name)?,
    };

    // The formula follows the name. It isn't read from the end of the record
    // because extra data, such as the values of an array constant, can follow
    // the formula.
    let start = 14 + name_len;
    let Some(rgce) = r.data.get(start..start + cce) else {
        return Err(XlsError::Len {
            typ: "Lbl formula",
            expected: start + cce,
            found: r.data.len(),
        });
    };
    Ok((name, rgce))
}

fn parse_extern_sheet(r: &Record<'_>, biff: Biff) -> Vec<Xti> {
    match biff {
        Biff::Biff8 => {
            // Single record with cXTI count + array of 6-byte XTI structs
            let cxti = read_u16(r.data) as usize;
            r.data[2..]
                .as_chunks::<6>()
                .0
                .iter()
                .take(cxti)
                .map(|xti| Xti {
                    isup_book: read_u16(&xti[..2]),
                    itab_first: read_i16(&xti[2..4]),
                    _itab_last: read_i16(&xti[4..]),
                })
                .collect()
        }
        // BIFF5 and earlier: individual sheet name references; formula
        // tokens embed sheet indices directly, so no XTI table needed.
        Biff::Biff2 | Biff::Biff3 | Biff::Biff4 | Biff::Biff5 => Vec::new(),
    }
}

/// The maximum length of a sheet name in a `BoundSheet8` record, whose length
/// field has one byte. Excel's own limit is 31.
const MAX_SHEET_NAME_LEN: usize = 255;

/// Read a `SupBook` record: `ctab(2) cch(2)`, followed by the path of the
/// workbook and the names of its `ctab` sheets unless `cch` marks this workbook
/// or an add-in.
///
/// Names that can't be read are left out, since they are only used to write
/// formulas. So are names over [`MAX_SHEET_NAME_LEN`], since each reference to
/// the sheet would hold a copy.
fn parse_sup_book(r: &Record<'_>, encoding: &XlsEncoding) -> Result<SupBook, XlsError> {
    r.need_len(4, "SupBook")?;
    let ctab = usize::from(read_u16(r.data));
    let cch = match read_u16(&r.data[2..]) {
        0x0401 => return Ok(SupBook::Internal),
        0x3A01 => return Ok(SupBook::NoSheets),
        cch => usize::from(cch),
    };

    let mut names = Vec::new();
    let mut data = &r.data[4..];
    let mut path = String::new();
    if let Ok(len) = read_unicode_string_no_cch(encoding, data, cch, &mut path) {
        match path.as_str() {
            // A link to the same sheet.
            "\0" => return Ok(SupBook::Internal),
            // An unused link.
            " " => return Ok(SupBook::NoSheets),
            _ => (),
        }
        data = &data[len..];
        while names.len() < ctab && data.len() > 2 {
            let mut name = String::new();
            let cch = usize::from(read_u16(data));
            let Ok(len) = read_unicode_string_no_cch(encoding, &data[2..], cch, &mut name) else {
                break;
            };
            // Keep the position of a name that is too long, for the next sheets.
            names.push((cch <= MAX_SHEET_NAME_LEN).then_some(name));
            data = &data[2 + len..];
        }
    }
    Ok(SupBook::External(names))
}

fn parse_number(r: &[u8], formats: &[CellFormat], is_1904: bool) -> Result<Cell<Data>, XlsError> {
    if r.len() < 14 {
        return Err(XlsError::Len {
            typ: "number",
            expected: 14,
            found: r.len(),
        });
    }
    let row = read_u16(r) as u32;
    let col = read_u16(&r[2..]) as u32;
    let v = read_f64(&r[6..]);
    let format = formats.get(read_u16(&r[4..]) as usize);

    Ok(Cell::new((row, col), format_excel_f64(v, format, is_1904)))
}

fn parse_bool_err(r: &[u8]) -> Result<Cell<Data>, XlsError> {
    if r.len() < 8 {
        return Err(XlsError::Len {
            typ: "BoolErr",
            expected: 8,
            found: r.len(),
        });
    }
    let row = read_u16(r);
    let col = read_u16(&r[2..]);
    let pos = (row as u32, col as u32);
    match r[7] {
        0x00 => Ok(Cell::new(pos, Data::Bool(r[6] != 0))),
        0x01 => Ok(Cell::new(pos, parse_err(r[6])?)),
        e => Err(XlsError::Unrecognized {
            typ: "fError",
            val: e,
        }),
    }
}

fn parse_err(e: u8) -> Result<Data, XlsError> {
    match e {
        0x00 => Ok(Data::Error(CellErrorType::Null)),
        0x07 => Ok(Data::Error(CellErrorType::Div0)),
        0x0F => Ok(Data::Error(CellErrorType::Value)),
        0x17 => Ok(Data::Error(CellErrorType::Ref)),
        0x1D => Ok(Data::Error(CellErrorType::Name)),
        0x24 => Ok(Data::Error(CellErrorType::Num)),
        0x2A => Ok(Data::Error(CellErrorType::NA)),
        0x2B => Ok(Data::Error(CellErrorType::GettingData)),
        e => Err(XlsError::Unrecognized {
            typ: "error",
            val: e,
        }),
    }
}

fn parse_rk(r: &[u8], formats: &[CellFormat], is_1904: bool) -> Result<Cell<Data>, XlsError> {
    if r.len() < 10 {
        return Err(XlsError::Len {
            typ: "rk",
            expected: 10,
            found: r.len(),
        });
    }
    let row = read_u16(r);
    let col = read_u16(&r[2..]);

    Ok(Cell::new(
        (row as u32, col as u32),
        rk_num(&r[4..10], formats, is_1904),
    ))
}

fn parse_merge_cells(r: &[u8], merge_cells: &mut Vec<Dimensions>) -> Result<(), XlsError> {
    let count = read_u16(r);

    for i in 0..count {
        let offset: usize = (2 + i * 8).into();

        let rf = read_u16(&r[offset..]);
        let rl = read_u16(&r[offset + 2..]);
        let cf = read_u16(&r[offset + 4..]);
        let cl = read_u16(&r[offset + 6..]);

        merge_cells.push(Dimensions {
            start: (rf.into(), cf.into()),
            end: (rl.into(), cl.into()),
        });
    }

    Ok(())
}

fn parse_mul_rk(
    r: &[u8],
    cells: &mut Vec<Cell<Data>>,
    formats: &[CellFormat],
    is_1904: bool,
) -> Result<(), XlsError> {
    if r.len() < 6 {
        return Err(XlsError::Len {
            typ: "rk",
            expected: 6,
            found: r.len(),
        });
    }

    let row = read_u16(r);
    let col_first = read_u16(&r[2..]);
    let col_last = read_u16(&r[r.len() - 2..]);

    // Widen the column difference before addition so a full u16 range does
    // not overflow.
    let Some(col_count) = col_last
        .checked_sub(col_first)
        .map(|diff| usize::from(diff) + 1)
    else {
        return Err(XlsError::Len {
            typ: "MulRk column",
            expected: usize::from(col_first),
            found: usize::from(col_last),
        });
    };

    let expected = 6 + 6 * col_count;
    if r.len() != expected {
        return Err(XlsError::Len {
            typ: "rk",
            expected,
            found: r.len(),
        });
    }

    for (col, rk) in (col_first as u32..).zip(r[4..r.len() - 2].chunks(6)) {
        cells.push(Cell::new((row as u32, col), rk_num(rk, formats, is_1904)));
    }
    Ok(())
}

fn rk_num(rk: &[u8], formats: &[CellFormat], is_1904: bool) -> Data {
    let d100 = (rk[2] & 1) != 0;
    let is_int = (rk[2] & 2) != 0;
    let format = formats.get(read_u16(rk) as usize);

    let mut v = [0u8; 8];
    v[4..].copy_from_slice(&rk[2..]);
    v[4] &= 0xFC;
    if is_int {
        let v = (read_i32(&v[4..8]) >> 2) as i64;
        if d100 && v % 100 != 0 {
            format_excel_f64(v as f64 / 100.0, format, is_1904)
        } else {
            format_excel_i64(if d100 { v / 100 } else { v }, format, is_1904)
        }
    } else {
        let v = read_f64(&v);
        format_excel_f64(if d100 { v / 100.0 } else { v }, format, is_1904)
    }
}

/// `ShortXLUnicodeString` [MS-XLS 2.5.240]
fn parse_short_string(
    r: &mut Record<'_>,
    encoding: &XlsEncoding,
    biff: Biff,
) -> Result<String, XlsError> {
    let biff8 = matches!(biff, Biff::Biff8);
    if r.data.is_empty() || r.data.len() < 2 && biff8 {
        return Err(XlsError::Len {
            typ: "short string",
            expected: if biff8 { 2 } else { 1 },
            found: r.data.len(),
        });
    }

    let cch = r.data[0] as usize;
    r.data = &r.data[1..];
    let mut high_byte = None;

    if biff8 {
        high_byte = Some(r.data[0] & 0x1 != 0);
        r.data = &r.data[1..];
    }

    let mut s = String::with_capacity(cch);
    encoding.decode_to(r.data, cch, &mut s, high_byte);
    Ok(s)
}

/// `XLUnicodeString` [MS-XLS 2.5.294]
fn parse_string(r: &[u8], encoding: &XlsEncoding, biff: Biff) -> Result<String, XlsError> {
    let (mut high_byte, expected) = match biff {
        Biff::Biff2 | Biff::Biff3 | Biff::Biff4 | Biff::Biff5 => (None, 2),
        Biff::Biff8 => (Some(false), 3),
    };
    if r.len() < expected {
        if 2 == r.len() && read_u16(r) == 0 {
            // tests/OOM_alloc2.xls
            return Ok(String::new());
        }
        return Err(XlsError::Len {
            typ: "string",
            expected,
            found: r.len(),
        });
    }
    // delay populating Some(_) variant until length checks guarantee r[2] can't crash
    high_byte = high_byte.map(|_| r[2] & 0x1 != 0);

    let cch = read_u16(r) as usize;
    let mut s = String::with_capacity(cch);
    encoding.decode_to(&r[expected..], cch, &mut s, high_byte);
    Ok(s)
}

/// Parse a `String` record, the text result of a formula. In BIFF8, text that is
/// too long for the record continues in the `Continue` records after it.
fn parse_formula_string(
    r: &mut Record<'_>,
    encoding: &XlsEncoding,
    biff: Biff,
) -> Result<String, XlsError> {
    if r.cont.is_empty() || !matches!(biff, Biff::Biff8) {
        return parse_string(r.data, encoding, biff);
    }
    r.need_len(3, "String")?;
    let cch = usize::from(read_u16(r.data));
    let high_byte = r.data[2] & 0x1 != 0;
    r.data = &r.data[3..];
    read_dbcs(encoding, cch, r, high_byte)
}

fn parse_label(r: &[u8], encoding: &XlsEncoding, biff: Biff) -> Result<Cell<Data>, XlsError> {
    if r.len() < 6 {
        return Err(XlsError::Len {
            typ: "label",
            expected: 6,
            found: r.len(),
        });
    }
    let row = read_u16(r);
    let col = read_u16(&r[2..]);
    let _ixfe = read_u16(&r[4..]);
    Ok(Cell::new(
        (row as u32, col as u32),
        Data::String(parse_string(&r[6..], encoding, biff)?),
    ))
}

fn parse_label_sst(r: &[u8], strings: &[String]) -> Result<Option<Cell<Data>>, XlsError> {
    if r.len() < 10 {
        return Err(XlsError::Len {
            typ: "label sst",
            expected: 10,
            found: r.len(),
        });
    }
    let row = read_u16(r);
    let col = read_u16(&r[2..]);
    let i = read_u32(&r[6..]) as usize;
    if let Some(s) = strings.get(i) {
        return Ok(Some(Cell::new(
            (row as u32, col as u32),
            Data::String(s.clone()),
        )));
    }
    Ok(None)
}

fn parse_dimensions(r: &[u8]) -> Result<Dimensions, XlsError> {
    let (rf, rl, mut cf, cl) = match r.len() {
        10 => (
            read_u16(&r[0..2]) as u32,
            read_u16(&r[2..4]) as u32,
            read_u16(&r[4..6]) as u32,
            read_u16(&r[6..8]) as u32,
        ),
        // The BIFF8 record is 14 bytes but some writers add 2 more, which are
        // ignored.
        14 | 16 => (
            read_u32(&r[0..4]),
            read_u32(&r[4..8]),
            read_u16(&r[8..10]) as u32,
            read_u16(&r[10..12]) as u32,
        ),
        _ => {
            return Err(XlsError::Len {
                typ: "dimensions",
                expected: 14,
                found: r.len(),
            });
        }
    };
    // 2.5.53 ColU must be <= 0xFF, if larger, reasonable to assume
    // starts at 0
    // tests/OOM_alloc2.xls
    if 0xFF < cf || cl < cf {
        cf = 0;
    }
    if 1 <= rl && 1 <= cl {
        Ok(Dimensions::new((rf, cf), (rl - 1, cl - 1)))
    } else {
        Ok(Dimensions::new((rf, cf), (rf, cf)))
    }
}

// Parse the Excel xls Shared String Table (SST). See [MS-XLS] 2.4.265.
//
// https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/b6231b92-d32e-4626-badd-c3310a672bab
fn parse_sst(r: &mut Record<'_>, encoding: &XlsEncoding) -> Result<Vec<String>, XlsError> {
    if r.data.len() < 8 {
        return Err(XlsError::Len {
            typ: "sst",
            expected: 8,
            found: r.data.len(),
        });
    }
    let mut sst = vec![];

    // Skip cstTotal and cstUnique headers in SST record.
    r.data = &r.data[8..];

    while !r.data.is_empty() || r.continue_record() {
        sst.push(read_rich_extended_string(r, encoding)?);
    }

    Ok(sst)
}

/// Decode XF (extract only ifmt - Format identifier)
///
/// See: <https://learn.microsoft.com/ru-ru/openspecs/office_file_formats/ms-xls/993d15c4-ec04-43e9-ba36-594dfb336c6d>
fn parse_xf(r: &Record<'_>) -> Result<u16, XlsError> {
    if r.data.len() < 4 {
        return Err(XlsError::Len {
            typ: "xf",
            expected: 4,
            found: r.data.len(),
        });
    }

    Ok(read_u16(&r.data[2..]))
}

/// Decode Format [MS-XLS 2.4.126]
///
/// See: <https://learn.microsoft.com/ru-ru/openspecs/office_file_formats/ms-xls/300280fd-e4fe-4675-a924-4d383af48d3b>
fn parse_format(
    r: &mut Record<'_>,
    encoding: &XlsEncoding,
    biff: Biff,
) -> Result<(u16, CellFormat), XlsError> {
    if r.data.len() < 2 {
        return Err(XlsError::Len {
            typ: "format",
            expected: 2,
            found: r.data.len(),
        });
    }
    // The specification restricts `ifmt` to a few ranges but some writers use
    // other ids, for example ones that start their custom formats at 50. The
    // format string in the record is used for any id so that it takes
    // precedence over the built-in format with the same id.
    let ifmt = read_u16(r.data);

    // BIFF8 stores the format string as an `XLUnicodeString` with a 16-bit
    // length. Earlier versions store a byte string with an 8-bit length.
    let s = match biff {
        Biff::Biff8 => parse_string(&r.data[2..], encoding, biff)?,
        Biff::Biff2 | Biff::Biff3 | Biff::Biff4 | Biff::Biff5 => {
            r.data = &r.data[2..];
            parse_short_string(r, encoding, biff)?
        }
    };
    Ok((ifmt, detect_custom_number_format(&s)))
}

/// Decode `XLUnicodeRichExtendedString` [MS-XLS 2.5.293].
///
/// See: <https://docs.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/173d9f51-e5d3-43da-8de2-be7f22e119b9>
fn read_rich_extended_string(
    r: &mut Record<'_>,
    encoding: &XlsEncoding,
) -> Result<String, XlsError> {
    if r.data.is_empty() {
        // spec violation: at very least cch and flags should be present
        return Ok(String::new());
    }
    if r.data.len() < 3 {
        return Err(XlsError::Len {
            typ: "rich extended string",
            expected: 3,
            found: r.data.len(),
        });
    }

    let cch = read_u16(r.data) as usize;
    let flags = r.data[2];

    r.data = &r.data[3..];

    let high_byte = flags & 0x1 != 0;

    // how many FormatRun in rgRun data block
    let mut c_run = 0;

    // how many bytes in ExtRst data block
    let mut cb_ext_rst = 0;

    // If flag fRichSt is set, read cRun and advance.
    if flags & 0x8 != 0 {
        r.need_len(2, "rich extended string")?;
        c_run = read_u16(r.data) as usize;
        r.data = &r.data[2..];
    }

    // If flag fExtSt is set, read cbExtRst and advance.
    if flags & 0x4 != 0 {
        r.need_len(4, "rich extended string")?;
        // Per MS-XLS 2.5.293, cbExtRst is a signed 32-bit integer that must be
        // non-negative. Reject negative values immediately without sign-extending
        // i32 to usize.
        cb_ext_rst =
            usize::try_from(read_i32(r.data)).map_err(|_| XlsError::ContinueRecordTooShort)?;
        r.data = &r.data[4..];
    }

    // read rgb data block for the string we want
    let s = read_dbcs(encoding, cch, r, high_byte)?;

    // skip rgRun data block. Note: each FormatRun contain 4 bytes.
    r.skip(c_run * 4)?;

    // skip ExtRst data block.
    r.skip(cb_ext_rst)?;

    Ok(s)
}

fn read_dbcs(
    encoding: &XlsEncoding,
    mut len: usize,
    r: &mut Record<'_>,
    mut high_byte: bool,
) -> Result<String, XlsError> {
    let mut s = String::with_capacity(len);
    while len > 0 {
        let (l, at) = encoding.decode_to(r.data, len, &mut s, Some(high_byte));
        let last = if high_byte && at >= 2 {
            read_u16(&r.data[at - 2..])
        } else {
            0
        };
        r.data = &r.data[at..];
        len -= l;
        if len > 0 {
            if r.continue_record() {
                // Every CONTINUE record that resumes string data starts with a
                // one-byte option flags field.
                let Some((&flags, rest)) = r.data.split_first() else {
                    return Err(XlsError::ContinueRecordTooShort);
                };
                high_byte = flags & 0x1 != 0;
                r.data = rest;
                // A surrogate pair can be split over two records. Its first
                // half has been read as a replacement character.
                if high_byte && r.data.len() >= 2 {
                    let pair = [last, read_u16(r.data)];
                    if let Some(Ok(c @ '\u{10000}'..)) = char::decode_utf16(pair).next() {
                        s.pop();
                        s.push(c);
                        r.data = &r.data[2..];
                        len -= 1;
                    }
                }
            } else {
                return Err(XlsError::EoStream("dbcs"));
            }
        }
    }
    Ok(s)
}

/// Reads an `XLUnicodeStringNoCch` of `len` characters and
/// returns the number of bytes consumed.
///
/// The character data is 1 byte per character when `fHighByte` is 0, and
/// 2 bytes per character (UTF-16LE) when `fHighByte` is 1.
fn read_unicode_string_no_cch(
    encoding: &XlsEncoding,
    buf: &[u8],
    len: usize,
    s: &mut String,
) -> Result<usize, XlsError> {
    let Some(&flags) = buf.first() else {
        return Err(XlsError::Len {
            expected: 1,
            found: 0,
            typ: "XLUnicodeStringNoCch",
        });
    };
    let high_byte = flags & 0x1 != 0;
    let consumed = 1 + if high_byte { 2 * len } else { len };
    if buf.len() < consumed {
        return Err(XlsError::Len {
            expected: consumed,
            found: buf.len(),
            typ: "XLUnicodeStringNoCch",
        });
    }
    encoding.decode_to(&buf[1..consumed], len, s, Some(high_byte));
    Ok(consumed)
}

struct Record<'a> {
    typ: u16,
    data: &'a [u8],
    cont: Vec<&'a [u8]>,
}

impl Record<'_> {
    fn continue_record(&mut self) -> bool {
        if self.cont.is_empty() {
            false
        } else {
            self.data = self.cont.remove(0);
            true
        }
    }

    /// Check that the record body holds at least `len` bytes.
    fn need_len(&self, len: usize, typ: &'static str) -> Result<(), XlsError> {
        if self.data.len() < len {
            return Err(XlsError::Len {
                expected: len,
                found: self.data.len(),
                typ,
            });
        }
        Ok(())
    }

    fn skip(&mut self, mut len: usize) -> Result<(), XlsError> {
        while len > 0 {
            if self.data.is_empty() && !self.continue_record() {
                return Err(XlsError::ContinueRecordTooShort);
            }
            let l = min(len, self.data.len());
            let (_, next) = self.data.split_at(l);
            self.data = next;
            len -= l;
        }
        Ok(())
    }
}

// Simple Debug impl to dump record data in hex format.
impl fmt::Debug for Record<'_> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        writeln!(
            f,
            "\nRecord = 0x{:04X}, Length = 0x{:04X}, {}",
            self.typ,
            self.data.len(),
            self.data.len()
        )?;

        let mut iter = self.data.chunks(16);
        for chunk in iter.by_ref() {
            for byte in chunk {
                write!(f, "{byte:02X} ")?;
            }
            writeln!(f)?;
        }

        Ok(())
    }
}

struct RecordIter<'a> {
    stream: &'a [u8],
}

impl<'a> Iterator for RecordIter<'a> {
    type Item = Result<Record<'a>, XlsError>;
    fn next(&mut self) -> Option<Self::Item> {
        if self.stream.len() < 4 {
            return if self.stream.is_empty() {
                None
            } else {
                Some(Err(XlsError::EoStream("record type and length")))
            };
        }
        let t = read_u16(self.stream);
        let mut len = read_u16(&self.stream[2..]) as usize;
        if self.stream.len() < len + 4 {
            return Some(Err(XlsError::EoStream("record length")));
        }
        let (data, next) = self.stream.split_at(len + 4);
        self.stream = next;
        let d = &data[4..];

        // Append next record data if it is a Continue record
        let mut cont = Vec::new();
        if next.len() > 4 && read_u16(next) == 0x003C {
            while self.stream.len() > 4 && read_u16(self.stream) == 0x003C {
                len = read_u16(&self.stream[2..]) as usize;
                if self.stream.len() < len + 4 {
                    return Some(Err(XlsError::EoStream("continue record length")));
                }
                let sp = self.stream.split_at(len + 4);
                cont.push(&sp.0[4..]);
                self.stream = sp.1;
            }
        }

        Some(Ok(Record {
            typ: t,
            data: d,
            cont,
        }))
    }
}

/// Get the name of the sheet that an XTI refers to, as written in a formula.
///
/// A sheet of another workbook is written as `[1]Sheet1`, where the number is
/// the position of the workbook among the other workbooks.
fn xti_sheet_name(xti: &Xti, sup_books: &[SupBook], sheets: &[(usize, String)]) -> String {
    // A negative index is a deleted sheet, or a reference to a whole workbook.
    let name = usize::try_from(xti.itab_first).ok().and_then(|itab| {
        let isup_book = usize::from(xti.isup_book);
        match sup_books.get(isup_book) {
            Some(SupBook::NoSheets) => None,
            Some(SupBook::External(names)) => {
                let book = sup_books[..=isup_book]
                    .iter()
                    .filter(|book| matches!(book, SupBook::External(_)))
                    .count();
                names
                    .get(itab)?
                    .as_ref()
                    .map(|name| quote_external_sheet_name(book, name))
            }
            // Before BIFF8 there are no SupBook records.
            Some(SupBook::Internal) | None => sheets
                .get(itab)
                .map(|(_, name)| quote_sheet_name(name).into_owned()),
        }
    });
    name.unwrap_or_else(|| "#REF".to_string())
}

/// Get the name of the sheet that the `ixti` of a 3D reference token refers to.
fn extern_sheet(ixti: usize, xti_sheets: &[String]) -> &str {
    xti_sheets.get(ixti).map_or("#REF", |s| s)
}

/// Read a `RefU`: `rwFirst(2) rwLast(2) colFirst(1) colLast(1)`.
///
/// This is the range header on `ShrFmla` and `Array` records. Its columns are a
/// single byte each.
fn parse_ref_u(data: &[u8]) -> Option<Dimensions> {
    (data.len() >= 6).then(|| Dimensions {
        start: (read_u16(&data[0..2]) as u32, data[4] as u32),
        end: (read_u16(&data[2..4]) as u32, data[5] as u32),
    })
}

/// Split a `ShrFmla` or `Array` record into the range it covers and its
/// formula, which starts at `offset`.
///
/// Returns `None` if the record is too short to hold the range, or if there is
/// nothing after `offset`.
fn parse_shared_formula(data: &[u8], offset: usize) -> Option<(Dimensions, Vec<u8>)> {
    let range = parse_ref_u(data)?;
    let formula = data.get(offset..).filter(|formula| !formula.is_empty())?;
    Some((range, formula.to_vec()))
}

/// Sign-extend the low `bits` of `v`.
fn sign_extend(v: u32, bits: u32) -> i32 {
    let shift = 32 - bits;
    ((v << shift) as i32) >> shift
}

/// A cell reference in the form `push_cell_ref()` takes: the row, and a ColRelU
/// holding the column under the colRelative and rowRelative flags.
type CellRef = (u32, u16);

/// Read a `PtgRefN` operand, a cell reference whose relative parts are
/// offsets from `anchor`.
///
/// Returns the reference and the number of bytes read. A relative row is a
/// signed 16-bit offset in BIFF8 and a signed 14-bit offset before it. A
/// relative column is a signed 8-bit offset. Both wrap around at the edge of
/// the sheet.
fn read_ref_n(
    rgce: &[u8],
    anchor: (u32, u32),
    is_pre_biff8: bool,
) -> Result<(CellRef, usize), XlsError> {
    let need = if is_pre_biff8 { 3 } else { 4 };
    if rgce.len() < need {
        return Err(XlsError::Len {
            expected: need,
            found: rgce.len(),
            typ: "PtgRefN",
        });
    }

    let (row_field, col_field, flags, row_bits, col_bits) = if is_pre_biff8 {
        // BIFF2-5: rw(2) holds the row in its low 14 bits, followed by the
        // colRelative and rowRelative flags. The column is a single byte.
        let rw = read_u16(rgce);
        (
            u32::from(rw & 0x3FFF),
            u32::from(rgce[2]),
            rw & (ROW_RELATIVE | COL_RELATIVE),
            14,
            8,
        )
    } else {
        // BIFF8: rw(2) is the full row. grbitCol(2) is a ColRelNegU. Its
        // column is in the low 8 bits, since BIFF8 has 256 columns, followed
        // by six unused bits and then the colRelative and rowRelative flags.
        let col = read_u16(&rgce[2..4]);
        (
            u32::from(read_u16(rgce)),
            u32::from(col & 0x00FF),
            col & (ROW_RELATIVE | COL_RELATIVE),
            16,
            8,
        )
    };

    // Apply the relative offsets. Masking to the field width at the end makes
    // a reference that runs off the sheet wrap around it.
    let row = if flags & ROW_RELATIVE != 0 {
        (anchor.0 as i32).wrapping_add(sign_extend(row_field, row_bits)) as u32
    } else {
        row_field
    };
    let col = if flags & COL_RELATIVE != 0 {
        (anchor.1 as i32).wrapping_add(sign_extend(col_field, col_bits)) as u32
    } else {
        col_field
    };

    let cell = (
        row & ((1 << row_bits) - 1),
        ((col & ((1 << col_bits) - 1)) as u16) | flags,
    );
    Ok((cell, need))
}

/// Read a `PtgAreaN` operand as its two corners, each in the form
/// `read_ref_n()` returns, and the number of bytes read.
fn read_area_n(
    rgce: &[u8],
    anchor: (u32, u32),
    is_pre_biff8: bool,
) -> Result<(CellRef, CellRef, usize), XlsError> {
    let need = if is_pre_biff8 { 6 } else { 8 };
    if rgce.len() < need {
        return Err(XlsError::Len {
            expected: need,
            found: rgce.len(),
            typ: "PtgAreaN",
        });
    }
    // Corners are stored grouped: both rows, then both columns. Re-pack each
    // corner into the layout `read_ref_n` expects.
    let (first_bytes, second_bytes, ref_len) = if is_pre_biff8 {
        (
            [rgce[0], rgce[1], rgce[4], 0],
            [rgce[2], rgce[3], rgce[5], 0],
            3,
        )
    } else {
        (
            [rgce[0], rgce[1], rgce[4], rgce[5]],
            [rgce[2], rgce[3], rgce[6], rgce[7]],
            4,
        )
    };
    let (first, _) = read_ref_n(&first_bytes[..ref_len], anchor, is_pre_biff8)?;
    let (second, _) = read_ref_n(&second_bytes[..ref_len], anchor, is_pre_biff8)?;
    Ok((first, second, need))
}

/// Whether a cell-parsed formula starts with a `PtgExp` pointing at a shared
/// formula.
///
/// Such a cell belongs to a shared or array formula whose tokens are in a
/// separate `ShrFmla` or `Array` record, so it has no formula of its own.
fn is_shared_formula_cell(rgce: &[u8]) -> bool {
    if rgce.len() < 3 {
        return false;
    }
    let cce = read_u16(rgce) as usize;
    cce > 0 && rgce.len() >= 2 + cce && rgce[2] == 0x01
}

/// Get the zero-based `(row, col)` of the cell that a `PtgExp` refers to.
///
/// `rgce` is a cell-parsed formula that starts with a `PtgExp`. The cell is the
/// one whose formula the `ShrFmla` or `Array` record follows.
fn ptg_exp_cell(rgce: &[u8]) -> Option<CellPos> {
    let operand = rgce.get(3..7)?;
    Some((
        u32::from(read_u16(operand)),
        u32::from(read_u16(&operand[2..])),
    ))
}

/// Parse the `NameParsedFormula` token stream of a `Lbl` record.
fn parse_defined_name_formula(
    rgce: &[u8],
    xti_sheets: &[String],
    names: &[(String, String)],
    encoding: &XlsEncoding,
    biff: Biff,
) -> Result<String, XlsError> {
    if rgce.is_empty() {
        return Ok("empty rgce".to_string());
    }
    match parse_formula_tokens(rgce, xti_sheets, names, encoding, biff, (0, 0)) {
        Ok(formula) => Ok(formula),
        Err(XlsError::Unrecognized { typ: "ptg", val }) => Ok(format!("Unsupported ptg: {val:x}")),
        Err(e @ XlsError::Len { .. }) => Err(e),
        Err(e) => Ok(format!("Unrecognised formula: {e:?}")),
    }
}

/// Formula parsing
///
/// `CellParsedFormula` [MS-XLS 2.5.198.3]
///
/// `anchor` is the cell owning the formula, as a zero-based `(row, col)`. The
/// `N`-class tokens `PtgRefN` and `PtgAreaN`, which shared and array formulas
/// are built from, store offsets from the evaluating cell rather than absolute
/// positions, so they cannot be decoded without it.
fn parse_formula(
    rgce: &[u8],
    xti_sheets: &[String],
    names: &[(String, String)],
    encoding: &XlsEncoding,
    biff: Biff,
    anchor: (u32, u32),
) -> Result<String, XlsError> {
    check_token_len("formula", rgce, 2)?;
    let cce = read_u16(rgce) as usize;
    let Some(tokens) = rgce.get(2..2 + cce) else {
        return Err(XlsError::Len {
            typ: "formula",
            expected: 2 + cce,
            found: rgce.len(),
        });
    };
    parse_formula_tokens(tokens, xti_sheets, names, encoding, biff, anchor)
}

/// Parse a raw `rgce` token stream into a formula string.
fn parse_formula_tokens(
    mut rgce: &[u8],
    xti_sheets: &[String],
    names: &[(String, String)],
    encoding: &XlsEncoding,
    biff: Biff,
    anchor: (u32, u32),
) -> Result<String, XlsError> {
    let is_pre_biff8 = matches!(biff, Biff::Biff2 | Biff::Biff3 | Biff::Biff4 | Biff::Biff5);
    let mut stack = Vec::new();
    let mut formula = String::with_capacity(rgce.len());
    while !rgce.is_empty() {
        let ptg = rgce[0];
        rgce = &rgce[1..];
        match ptg {
            0x3a | 0x5a | 0x7a => {
                // PtgRef3d
                let (ixti, row, col, len) = if is_pre_biff8 {
                    // ixals(2) + reserved(8) + itabFirst(2) + itabLast(2) + rw(2) + col(1)
                    check_token_len("PtgRef3d", rgce, 17)?;
                    let rw = read_u16(&rgce[14..16]);
                    (
                        usize::from(read_u16(&rgce[10..12])),
                        u32::from(rw & 0x3FFF),
                        u16::from(rgce[16]) | (rw & (ROW_RELATIVE | COL_RELATIVE)),
                        17,
                    )
                } else {
                    // ixti(2) + rw(2) + col(2)
                    check_token_len("PtgRef3d", rgce, 6)?;
                    (
                        usize::from(read_u16(&rgce[0..2])),
                        u32::from(read_u16(&rgce[2..4])),
                        read_u16(&rgce[4..6]),
                        6,
                    )
                };
                stack.push(formula.len());
                formula.push_str(extern_sheet(ixti, xti_sheets));
                formula.push('!');
                push_cell_ref(row, col, &mut formula);
                rgce = &rgce[len..];
            }
            0x3b | 0x5b | 0x7b => {
                // PtgArea3d
                let (ixti, first, last, len) = if is_pre_biff8 {
                    // ixals(2) + reserved(8) + itabFirst(2) + itabLast(2) + rwFirst(2) + rwLast(2) + colFirst(1) + colLast(1)
                    check_token_len("PtgArea3d", rgce, 20)?;
                    let rw_first = read_u16(&rgce[14..16]);
                    let rw_last = read_u16(&rgce[16..18]);
                    (
                        usize::from(read_u16(&rgce[10..12])),
                        (
                            u32::from(rw_first & 0x3FFF),
                            u16::from(rgce[18]) | (rw_first & (ROW_RELATIVE | COL_RELATIVE)),
                        ),
                        (
                            u32::from(rw_last & 0x3FFF),
                            u16::from(rgce[19]) | (rw_last & (ROW_RELATIVE | COL_RELATIVE)),
                        ),
                        20,
                    )
                } else {
                    // ixti(2) + rwFirst(2) + rwLast(2) + colFirst(2) + colLast(2)
                    check_token_len("PtgArea3d", rgce, 10)?;
                    (
                        usize::from(read_u16(&rgce[0..2])),
                        (u32::from(read_u16(&rgce[2..4])), read_u16(&rgce[6..8])),
                        (u32::from(read_u16(&rgce[4..6])), read_u16(&rgce[8..10])),
                        10,
                    )
                };
                stack.push(formula.len());
                formula.push_str(extern_sheet(ixti, xti_sheets));
                formula.push('!');
                push_cell_ref(first.0, first.1, &mut formula);
                formula.push(':');
                push_cell_ref(last.0, last.1, &mut formula);
                rgce = &rgce[len..];
            }
            0x3c | 0x5c | 0x7c => {
                // PtgRefErr3d
                let (ixti, len) = if is_pre_biff8 {
                    check_token_len("PtgRefErr3d", rgce, 17)?;
                    (usize::from(read_u16(&rgce[10..12])), 17)
                } else {
                    check_token_len("PtgRefErr3d", rgce, 6)?;
                    (usize::from(read_u16(&rgce[0..2])), 6)
                };
                stack.push(formula.len());
                formula.push_str(extern_sheet(ixti, xti_sheets));
                formula.push('!');
                formula.push_str("#REF!");
                rgce = &rgce[len..];
            }
            0x3d | 0x5d | 0x7d => {
                // PtgAreaErr3d
                let (ixti, len) = if is_pre_biff8 {
                    check_token_len("PtgAreaErr3d", rgce, 20)?;
                    (usize::from(read_u16(&rgce[10..12])), 20)
                } else {
                    check_token_len("PtgAreaErr3d", rgce, 10)?;
                    (usize::from(read_u16(&rgce[0..2])), 10)
                };
                stack.push(formula.len());
                formula.push_str(extern_sheet(ixti, xti_sheets));
                formula.push('!');
                formula.push_str("#REF!");
                rgce = &rgce[len..];
            }
            0x01 => {
                // PtgExp: a lone PtgExp is resolved earlier from its shared or
                // array formula, so one found here is unexpected and is skipped.
                debug!("ignoring PtgExp that isn't a cell's only token");
                stack.push(formula.len());
                // The operand is the row and column of the first cell of the
                // shared formula's range.
                if rgce.len() < 4 {
                    return Err(XlsError::Len {
                        expected: 4,
                        found: rgce.len(),
                        typ: "PtgExp",
                    });
                }
                rgce = &rgce[4..];
            }
            0x03..=0x11 => {
                // binary operation
                let e2 = stack.pop().ok_or(XlsError::StackLen)?;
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
                let e2 = formula.split_off(e2);
                write!(&mut formula, "{op}{e2}").unwrap();
            }
            0x12 => {
                let e = stack.last().ok_or(XlsError::StackLen)?;
                formula.insert(*e, '+');
            }
            0x13 => {
                let e = stack.last().ok_or(XlsError::StackLen)?;
                formula.insert(*e, '-');
            }
            0x14 => {
                formula.push('%');
            }
            0x15 => {
                let e = stack.last().ok_or(XlsError::StackLen)?;
                formula.insert(*e, '(');
                formula.push(')');
            }
            0x16 => {
                stack.push(formula.len());
            }
            0x17 => {
                // PtgStr [MS-XLS 2.5.198.89]. In BIFF8 the literal is a
                // ShortXLUnicodeString: cch, a 1-byte grbit, then the
                // characters. Before BIFF8 it is a ShortByteString: cch
                // immediately followed by cch bytes, with no grbit.
                stack.push(formula.len());
                formula.push('\"');
                let Some(&cch) = rgce.first() else {
                    return Err(XlsError::Len {
                        expected: 1,
                        found: 0,
                        typ: "PtgStr",
                    });
                };
                let cch = cch as usize;
                let start = formula.len();
                if is_pre_biff8 {
                    if rgce.len() < 1 + cch {
                        return Err(XlsError::Len {
                            expected: 1 + cch,
                            found: rgce.len(),
                            typ: "PtgStr",
                        });
                    }
                    encoding.decode_to(&rgce[1..1 + cch], cch, &mut formula, None);
                    rgce = &rgce[1 + cch..];
                } else {
                    let consumed =
                        read_unicode_string_no_cch(encoding, &rgce[1..], cch, &mut formula)?;
                    rgce = &rgce[1 + consumed..];
                }
                escape_formula_string(&mut formula, start);
                formula.push('\"');
            }
            0x18 => {
                check_token_len("PtgExtended", rgce, 5)?;
                rgce = &rgce[5..];
            }
            0x19 => {
                check_token_len("PtgAttr", rgce, 1)?;
                let etpg = rgce[0];
                rgce = &rgce[1..];
                match etpg {
                    0x01 | 0x02 | 0x08 | 0x20 | 0x21 => {
                        check_token_len("PtgAttr", rgce, 2)?;
                        rgce = &rgce[2..];
                    }
                    0x04 => {
                        // PtgAttrChoose
                        check_token_len("PtgAttrChoose", rgce, 2)?;
                        let n = read_u16(&rgce[..2]) as usize + 1;
                        check_token_len("PtgAttrChoose", &rgce[2..], 2 * n)?;
                        rgce = &rgce[2 + 2 * n..]; // ignore
                    }
                    0x10 => {
                        check_token_len("PtgAttr", rgce, 2)?;
                        rgce = &rgce[2..];
                        let e = *stack.last().ok_or(XlsError::StackLen)?;
                        let e = formula.split_off(e);
                        write!(&mut formula, "SUM({e})").unwrap();
                    }
                    0x40 | 0x41 => {
                        // PtgAttrSpace
                        check_token_len("PtgAttrSpace", rgce, 2)?;
                        let e = *stack.last().ok_or(XlsError::StackLen)?;
                        let space = match rgce[0] {
                            0x00 | 0x02 | 0x04 | 0x06 => ' ',
                            0x01 | 0x03 | 0x05 => '\r',
                            val => {
                                return Err(XlsError::Unrecognized {
                                    typ: "PtgAttrSpaceType",
                                    val,
                                });
                            }
                        };
                        let cch = rgce[1];
                        for _ in 0..cch {
                            formula.insert(e, space);
                        }
                        rgce = &rgce[2..];
                    }
                    e => return Err(XlsError::Etpg(e)),
                }
            }
            0x1C => {
                check_token_len("PtgErr", rgce, 1)?;
                stack.push(formula.len());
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
                    e => {
                        return Err(XlsError::Unrecognized {
                            typ: "BErr",
                            val: e,
                        });
                    }
                }
            }
            0x1D => {
                check_token_len("PtgBool", rgce, 1)?;
                stack.push(formula.len());
                formula.push_str(if rgce[0] == 0 { "FALSE" } else { "TRUE" });
                rgce = &rgce[1..];
            }
            0x1E => {
                check_token_len("PtgInt", rgce, 2)?;
                stack.push(formula.len());
                write!(&mut formula, "{}", read_u16(rgce)).unwrap();
                rgce = &rgce[2..];
            }
            0x1F => {
                check_token_len("PtgNum", rgce, 8)?;
                stack.push(formula.len());
                write!(&mut formula, "{}", read_f64(rgce)).unwrap();
                rgce = &rgce[8..];
            }
            0x20 | 0x40 | 0x60 => {
                // PtgArray: ignore
                check_token_len("PtgArray", rgce, 7)?;
                stack.push(formula.len());
                formula.push_str("{PtgArray}");
                rgce = &rgce[7..];
            }
            0x21 | 0x22 | 0x41 | 0x42 | 0x61 | 0x62 => {
                let (iftab, argc) = match ptg {
                    0x22 | 0x42 | 0x62 => {
                        check_token_len("PtgFuncVar", rgce, 3)?;
                        let iftab = read_u16(&rgce[1..]) as usize;
                        let argc = rgce[0] as usize;
                        rgce = &rgce[3..];
                        (iftab, argc)
                    }
                    _ => {
                        check_token_len("PtgFunc", rgce, 2)?;
                        let iftab = read_u16(rgce) as usize;
                        if iftab >= crate::utils::FTAB_LEN {
                            return Err(XlsError::IfTab(iftab));
                        }
                        rgce = &rgce[2..];
                        let argc = crate::utils::FTAB_ARGC[iftab] as usize;
                        (iftab, argc)
                    }
                };
                if stack.len() < argc {
                    return Err(XlsError::StackLen);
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
                    formula.push_str(
                        crate::utils::FTAB
                            .get(iftab)
                            .ok_or(XlsError::IfTab(iftab))?,
                    );
                    formula.push('(');
                    for w in args.windows(2) {
                        formula.push_str(&fargs[w[0]..w[1]]);
                        formula.push(',');
                    }
                    formula.pop();
                    formula.push(')');
                } else {
                    stack.push(formula.len());
                    formula.push_str(
                        crate::utils::FTAB
                            .get(iftab)
                            .ok_or(XlsError::IfTab(iftab))?,
                    );
                    formula.push_str("()");
                }
            }
            0x23 | 0x43 | 0x63 => {
                check_token_len("PtgName", rgce, 4)?;
                // The name index is one-based, so zero refers to no name.
                let name = (read_u32(rgce) as usize)
                    .checked_sub(1)
                    .and_then(|iname| names.get(iname));
                stack.push(formula.len());
                formula.push_str(name.map_or("#REF!", |n| &*n.0));
                rgce = &rgce[4..];
            }
            0x2C | 0x4C | 0x6C => {
                // PtgRefN: PtgRef whose relative parts are offsets from `anchor`.
                let ((row, col), len) = read_ref_n(rgce, anchor, is_pre_biff8)?;
                stack.push(formula.len());
                push_cell_ref(row, col, &mut formula);
                rgce = &rgce[len..];
            }
            0x2D | 0x4D | 0x6D => {
                // PtgAreaN: the two-corner form of PtgRefN.
                let (first, last, len) = read_area_n(rgce, anchor, is_pre_biff8)?;
                stack.push(formula.len());
                push_cell_ref(first.0, first.1, &mut formula);
                formula.push(':');
                push_cell_ref(last.0, last.1, &mut formula);
                rgce = &rgce[len..];
            }
            0x24 | 0x44 | 0x64 => {
                check_token_len("PtgRef", rgce, if is_pre_biff8 { 3 } else { 4 })?;
                stack.push(formula.len());
                if is_pre_biff8 {
                    // BIFF2-5 PtgRef: rw(2 bytes, 14-bit row + 2 rel flags) + col(1 byte)
                    let rw_raw = read_u16(rgce);
                    let row = (rw_raw & 0x3FFF) + 1;
                    let col = rgce[2];
                    if rw_raw & COL_RELATIVE == 0 {
                        formula.push('$');
                    }
                    push_column(col as u32, &mut formula);
                    if rw_raw & ROW_RELATIVE == 0 {
                        formula.push('$');
                    }
                    formula.push_str(&format!("{row}"));
                    rgce = &rgce[3..];
                } else {
                    push_cell_ref(
                        u32::from(read_u16(&rgce[0..2])),
                        read_u16(&rgce[2..4]),
                        &mut formula,
                    );
                    rgce = &rgce[4..];
                }
            }
            0x25 | 0x45 | 0x65 => {
                check_token_len("PtgArea", rgce, if is_pre_biff8 { 6 } else { 8 })?;
                stack.push(formula.len());
                if is_pre_biff8 {
                    // BIFF2-5 PtgArea: rwFirst(2) + rwLast(2) + colFirst(1) + colLast(1) = 6 bytes
                    let row_first = (read_u16(&rgce[0..2]) & 0x3FFF) as u32 + 1;
                    let row_last = (read_u16(&rgce[2..4]) & 0x3FFF) as u32 + 1;
                    let col_first = rgce[4] as u32;
                    let col_last = rgce[5] as u32;
                    formula.push('$');
                    push_column(col_first, &mut formula);
                    write!(&mut formula, "${row_first}:$").unwrap();
                    push_column(col_last, &mut formula);
                    write!(&mut formula, "${row_last}").unwrap();
                    rgce = &rgce[6..];
                } else {
                    push_cell_ref(
                        u32::from(read_u16(&rgce[0..2])),
                        read_u16(&rgce[4..6]),
                        &mut formula,
                    );
                    formula.push(':');
                    push_cell_ref(
                        u32::from(read_u16(&rgce[2..4])),
                        read_u16(&rgce[6..8]),
                        &mut formula,
                    );
                    rgce = &rgce[8..];
                }
            }
            0x2A | 0x4A | 0x6A => {
                check_token_len("PtgRefErr", rgce, if is_pre_biff8 { 3 } else { 4 })?;
                stack.push(formula.len());
                formula.push_str("#REF!");
                rgce = &rgce[if is_pre_biff8 { 3 } else { 4 }..];
            }
            0x2B | 0x4B | 0x6B => {
                check_token_len("PtgAreaErr", rgce, if is_pre_biff8 { 6 } else { 8 })?;
                stack.push(formula.len());
                formula.push_str("#REF!");
                rgce = &rgce[if is_pre_biff8 { 6 } else { 8 }..];
            }
            0x26..=0x29 | 0x46..=0x49 | 0x66..=0x69 => {
                // PtgMemArea, PtgMemErr, PtgMemNoMem or PtgMemFunc. These mark
                // a reference subexpression of cce bytes that follows in the
                // token stream and leaves its own operand on the stack, so
                // only the token is skipped. All but PtgMemFunc have 4 unused
                // bytes before cce.
                let len = if matches!(ptg, 0x29 | 0x49 | 0x69) {
                    2
                } else {
                    6
                };
                check_token_len("PtgMem", rgce, len)?;
                let cce = read_u16(&rgce[len - 2..len]) as usize;
                rgce = &rgce[len..];
                check_token_len("PtgMem subexpression", rgce, cce)?;
            }
            0x39 | 0x59 => {
                // PtgNameX
                check_token_len("PtgNameX", rgce, 6)?;
                stack.push(formula.len());
                formula.push_str("[PtgNameX]");
                rgce = &rgce[6..];
            }
            _ => {
                return Err(XlsError::Unrecognized {
                    typ: "ptg",
                    val: ptg,
                });
            }
        }
    }
    if stack.len() == 1 {
        Ok(formula)
    } else {
        Err(XlsError::InvalidFormula {
            stack_size: stack.len(),
        })
    }
}

/// `FormulaValue` [MS-XLS 2.5.133]
fn parse_formula_value(
    r: &[u8],
    format: Option<&CellFormat>,
    is_1904: bool,
) -> Result<Option<Data>, XlsError> {
    match *r {
        // String, value should be in next record
        [0x00, .., 0xFF, 0xFF] => Ok(None),
        [0x01, _, b, .., 0xFF, 0xFF] => Ok(Some(Data::Bool(b != 0))),
        [0x02, _, e, .., 0xFF, 0xFF] => parse_err(e).map(Some),
        // ignore, return blank string value
        [0x03, _, .., 0xFF, 0xFF] => Ok(Some(Data::String("".to_string()))),
        [e, .., 0xFF, 0xFF] => Err(XlsError::Unrecognized {
            typ: "error",
            val: e,
        }),
        _ => Ok(Some(format_excel_f64(read_f64(r), format, is_1904))),
    }
}

// OfficeArtRecord [MS-ODRAW 1.3.1].
#[cfg(feature = "picture")]
struct ArtRecord<'a> {
    instance: u16,
    typ: u16,
    data: &'a [u8],
}

#[cfg(feature = "picture")]
struct ArtRecordIter<'a> {
    stream: &'a [u8],
}

#[cfg(feature = "picture")]
impl<'a> Iterator for ArtRecordIter<'a> {
    type Item = Result<ArtRecord<'a>, XlsError>;
    fn next(&mut self) -> Option<Self::Item> {
        if self.stream.len() < 8 {
            return if self.stream.is_empty() {
                None
            } else {
                Some(Err(XlsError::EoStream("art record header")))
            };
        }
        let ver_ins = read_u16(self.stream);
        let instance = ver_ins >> 4;
        let typ = read_u16(&self.stream[2..]);
        if typ < 0xF000 {
            return Some(Err(XlsError::Art("type range 0xF000 - 0xFFFF")));
        }
        let len = read_usize(&self.stream[4..]);
        if self.stream.len() < len + 8 {
            return Some(Err(XlsError::EoStream("art record length")));
        }
        let (d, next) = self.stream.split_at(len + 8);
        self.stream = next;
        let data = &d[8..];

        Some(Ok(ArtRecord {
            instance,
            typ,
            data,
        }))
    }
}

// Parsing pictures.
#[cfg(feature = "picture")]
fn parse_pictures(stream: &[u8]) -> Result<Vec<(String, Vec<u8>)>, XlsError> {
    let mut pics = Vec::new();
    let records = ArtRecordIter { stream };
    for record in records {
        let r = record?;
        match r.typ {
            // OfficeArtDggContainer [MS-ODRAW 2.2.12]
            // OfficeArtBStoreContainer [MS-ODRAW 2.2.20]
            0xF000 | 0xF001 => pics.extend(parse_pictures(r.data)?),
            // OfficeArtFBSE [MS-ODRAW 2.2.32]
            0xF007 => {
                let skip = 36 + r.data[33] as usize;
                pics.extend(parse_pictures(&r.data[skip..])?);
            }
            // OfficeArtBlip [MS-ODRAW 2.2.23]
            0xF01A | 0xF01B | 0xF01C | 0xF01D | 0xF01E | 0xF01F | 0xF029 | 0xF02A => {
                let ext_skip = match r.typ {
                    // OfficeArtBlipEMF [MS-ODRAW 2.2.24]
                    0xF01A => {
                        let skip = match r.instance {
                            0x3D4 => 50usize,
                            0x3D5 => 66,
                            _ => unreachable!(),
                        };
                        Ok(("emf", skip))
                    }
                    // OfficeArtBlipWMF [MS-ODRAW 2.2.25]
                    0xF01B => {
                        let skip = match r.instance {
                            0x216 => 50usize,
                            0x217 => 66,
                            _ => unreachable!(),
                        };
                        Ok(("wmf", skip))
                    }
                    // OfficeArtBlipPICT [MS-ODRAW 2.2.26]
                    0xF01C => {
                        let skip = match r.instance {
                            0x542 => 50usize,
                            0x543 => 66,
                            _ => unreachable!(),
                        };
                        Ok(("pict", skip))
                    }
                    // OfficeArtBlipJPEG [MS-ODRAW 2.2.27]
                    0xF01D | 0xF02A => {
                        let skip = match r.instance {
                            0x46A | 0x6E2 => 17usize,
                            0x46B | 0x6E3 => 33,
                            _ => unreachable!(),
                        };
                        Ok(("jpg", skip))
                    }
                    // OfficeArtBlipPNG [MS-ODRAW 2.2.28]
                    0xF01E => {
                        let skip = match r.instance {
                            0x6E0 => 17usize,
                            0x6E1 => 33,
                            _ => unreachable!(),
                        };
                        Ok(("png", skip))
                    }
                    // OfficeArtBlipDIB [MS-ODRAW 2.2.29]
                    0xF01F => {
                        let skip = match r.instance {
                            0x7A8 => 17usize,
                            0x7A9 => 33,
                            _ => unreachable!(),
                        };
                        Ok(("dib", skip))
                    }
                    // OfficeArtBlipTIFF [MS-ODRAW 2.2.30]
                    0xF029 => {
                        let skip = match r.instance {
                            0x6E4 => 17usize,
                            0x6E5 => 33,
                            _ => unreachable!(),
                        };
                        Ok(("tiff", skip))
                    }
                    _ => Err(XlsError::Art("picture type not support")),
                };
                let ext_skip = ext_skip?;
                pics.push((ext_skip.0.to_string(), Vec::from(&r.data[ext_skip.1..])));
            }
            _ => {}
        }
    }
    Ok(pics)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_string() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        parse_string(&[0, 1], &enc, Biff::Biff8).unwrap_err();
    }

    // A pre-BIFF8 PtgStr carries no grbit byte: `cch` is directly followed by
    // `cch` bytes. Decoding it as BIFF8 used to read one byte past the end of
    // the token stream and panic.
    #[test]
    fn test_parse_formula_ptgstr_biff5() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        // cce = 8, then PtgStr(0x17) cch=6 "SCHUCH" - the literal ends the rgce.
        let mut rgce = vec![8u8, 0, 0x17, 6];
        rgce.extend_from_slice(b"SCHUCH");
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff5, (0, 0)).unwrap();
        assert_eq!(f, "\"SCHUCH\"");
    }

    // The BIFF8 layout keeps its grbit byte.
    #[test]
    fn test_parse_formula_ptgstr_biff8() {
        // BIFF8 workbooks declare code page 1200 (UTF-16LE).
        let enc = XlsEncoding::from_codepage(1200).unwrap();
        // cce = 9, then PtgStr(0x17) cch=6, grbit=0 (compressed), "SCHUCH".
        let mut rgce = vec![9u8, 0, 0x17, 6, 0];
        rgce.extend_from_slice(b"SCHUCH");
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(f, "\"SCHUCH\"");
    }

    // Test that a double quote in a string literal is doubled in the formula
    // text, as Excel writes it.
    #[test]
    fn test_xls_formula_string_with_quotes() {
        // BIFF5 PtgStr: cch=5, then the bytes "q"q".
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        let mut rgce = vec![7, 0, 0x17, 5];
        rgce.extend_from_slice(b"\"q\"q\"");
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff5, (0, 0)).unwrap();
        assert_eq!(f, r#""""q""q""""#);

        // BIFF8 PtgStr, compressed: cch=3, grbit=0, then a"b.
        let enc = XlsEncoding::from_codepage(1200).unwrap();
        let rgce = cell_formula(&[0x17, 3, 0, b'a', b'"', b'b']);
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(f, r#""a""b""#);

        // BIFF8 PtgStr, UTF-16: cch=2, grbit=1, then "ä" and a quote,
        // concatenated with a literal that is only a quote.
        let rgce = cell_formula(&[0x17, 2, 1, 0xE4, 0, b'"', 0, 0x17, 1, 0, b'"', 0x08]);
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(f, r#""ä"""&"""""#);
    }

    // A truncated literal is an error, never a panic.
    #[test]
    fn test_parse_formula_ptgstr_truncated() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        // cce = 5 covers the whole token stream, but cch claims 6 bytes.
        let mut rgce = vec![5u8, 0, 0x17, 6];
        rgce.extend_from_slice(b"SCH");
        parse_formula(&rgce, &[], &[], &enc, Biff::Biff5, (0, 0)).unwrap_err();
    }

    // Test that a declared token stream length (cce) beyond the end of the
    // record returns an error instead of panicking.
    #[test]
    fn test_xls_formula_cce_past_record() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        // The declared length is 25, but only 22 bytes follow the length field.
        let mut rgce = vec![25u8, 0, 0x17, 6];
        rgce.extend_from_slice(b"SCH");
        rgce.extend_from_slice(&[0u8; 17]);
        parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap_err();
    }

    // Test that a PtgName with the one-based name index 0 resolves to #REF!
    // instead of panicking.
    #[test]
    fn test_xls_formula_name_index_zero() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        let rgce = cell_formula(&[0x23, 0, 0, 0, 0]);
        let formula = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(formula, "#REF!");
    }

    // Test that a well-formed formula still parses to the same text after the
    // token length checks.
    #[test]
    fn test_xls_formula_valid_tokens() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        // 1+2, then SUM over an absolute area written as an area token and a function token.
        let rgce = cell_formula(&[0x1E, 1, 0, 0x1E, 2, 0, 0x03]);
        let formula = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(formula, "1+2");
        let rgce = cell_formula(&[0x25, 0, 0, 1, 0, 0, 0, 1, 0, 0x22, 1, 4, 0]);
        let formula = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(formula, "SUM($A$1:$B$2)");
    }

    // Test that the PtgMem tokens before a reference subexpression are
    // skipped and the subexpression is read as the operand.
    #[test]
    fn test_xls_formula_ptg_mem_tokens() {
        let enc = XlsEncoding::from_codepage(1200).unwrap();
        // A1 B2:C3, an intersection of a reference and an area in a
        // PtgMemFunc subexpression, as Excel and LibreOffice write it.
        let rgce = cell_formula(&[
            0x29, 15, 0, // PtgMemFunc, cce = 15.
            0x44, 0, 0, 0, 0, // PtgRef $A$1.
            0x25, 1, 0, 2, 0, 1, 0, 2, 0,    // PtgArea $B$2:$C$3.
            0x0F, // PtgIsect.
        ]);
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(f, "$A$1 $B$2:$C$3");

        // SUM((A1,B2)), a union in a PtgMemArea subexpression.
        let rgce = cell_formula(&[
            0x26, 0, 0, 0, 0, 11, 0, // PtgMemArea, cce = 11.
            0x44, 0, 0, 0, 0, // PtgRef $A$1.
            0x44, 1, 0, 1, 0,    // PtgRef $B$2.
            0x10, // PtgUnion.
            0x15, // PtgParen.
            0x22, 1, 4, 0, // PtgFuncVar SUM with 1 argument.
        ]);
        let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
        assert_eq!(f, "SUM(($A$1,$B$2))");

        // PtgMemErr and PtgMemNoMem have the same layout as PtgMemArea.
        for ptg in [0x47, 0x68] {
            let rgce = cell_formula(&[ptg, 0, 0, 0, 0, 5, 0, 0x44, 0, 0, 0, 0]);
            let f = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap();
            assert_eq!(f, "$A$1");
        }

        // A token or subexpression cut short is an error.
        for tokens in [
            &[0x29, 15][..],
            &[0x26, 0, 0, 0, 0, 11][..],
            &[0x29, 6, 0, 0x44, 0, 0, 0, 0][..],
        ] {
            let rgce = cell_formula(tokens);
            parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0)).unwrap_err();
        }
    }

    // Test that a token whose operand is cut short by the end of the token
    // stream returns an error instead of panicking.
    #[test]
    fn test_xls_formula_truncated_tokens() {
        let enc = XlsEncoding::from_codepage(1252).unwrap();
        // Each stream ends in the middle of a token's operand.
        let streams: &[&[u8]] = &[
            &[0x3a],                // PtgRef3d with no operand.
            &[0x3a, 0, 0],          // PtgRef3d, ixti only.
            &[0x3b, 0, 0, 0, 0, 0], // PtgArea3d cut short.
            &[0x3c, 0],             // PtgRefErr3d cut short.
            &[0x3d, 0, 0, 0],       // PtgAreaErr3d cut short.
            &[0x18, 0, 0],          // PtgExtended cut short.
            &[0x19],                // PtgAttr with no etpg.
            &[0x19, 0x04, 1],       // PtgAttrChoose with truncated count.
            &[0x19, 0x40],          // PtgAttrSpace with no operand.
            &[0x1C],                // PtgErr with no operand.
            &[0x1D],                // PtgBool with no operand.
            &[0x1E, 0],             // PtgInt cut short.
            &[0x1F, 0, 0, 0],       // PtgNum cut short.
            &[0x20, 0, 0, 0],       // PtgArray cut short.
            &[0x22, 1, 0],          // PtgFuncVar cut short.
            &[0x21, 0],             // PtgFunc cut short.
            &[0x23, 0, 0],          // PtgName cut short.
            &[0x24, 0, 0],          // PtgRef cut short.
            &[0x25, 0, 0, 0, 0, 0], // PtgArea cut short.
            &[0x2A, 0, 0],          // PtgRefErr cut short.
            &[0x2B, 0, 0, 0],       // PtgAreaErr cut short.
            &[0x39, 0, 0],          // PtgNameX cut short.
        ];
        for tokens in streams {
            let rgce = cell_formula(tokens);
            let result = parse_formula(&rgce, &[], &[], &enc, Biff::Biff8, (0, 0));
            assert!(result.is_err(), "tokens {tokens:02x?} should error");
        }
    }

    /// Build a `cce`-prefixed formula from a token stream, in the form
    /// `parse_formula()` reads.
    fn cell_formula(tokens: &[u8]) -> Vec<u8> {
        let mut formula = (tokens.len() as u16).to_le_bytes().to_vec();
        formula.extend_from_slice(tokens);
        formula
    }

    /// Build a BIFF8 `PtgRefN` token: `rw(2) col(2)`.
    ///
    /// A relative `row` or `col` is a signed offset from the anchor cell. An
    /// absolute one is a zero-based index. The column is 8 bits wide, so a
    /// column offset of -1 is written as `0xFF`.
    fn ptg_ref_n(ptg: u8, row: i16, col: i8, row_rel: bool, col_rel: bool) -> Vec<u8> {
        let mut col_field = u16::from(col as u8);
        if col_rel {
            col_field |= COL_RELATIVE;
        }
        if row_rel {
            col_field |= ROW_RELATIVE;
        }
        let mut token = vec![ptg];
        token.extend_from_slice(&(row as u16).to_le_bytes());
        token.extend_from_slice(&col_field.to_le_bytes());
        token
    }

    /// Build a BIFF2-5 `PtgRefN` token with a relative row and column:
    /// `rw(2) col(1)`.
    ///
    /// The row offset is 14 bits wide and shares its field with the relative
    /// flags.
    fn ptg_ref_n_biff5(row: i16, col: i8) -> Vec<u8> {
        let rw = (row as u16 & 0x3FFF) | ROW_RELATIVE | COL_RELATIVE;
        let mut token = vec![0x4C];
        token.extend_from_slice(&rw.to_le_bytes());
        token.push(col as u8);
        token
    }

    /// Parse a token stream at `anchor`, with no sheet names, defined names or
    /// external references.
    fn parse(tokens: &[u8], anchor: (u32, u32), biff: Biff) -> String {
        let encoding = XlsEncoding::from_codepage(1200).unwrap();
        parse_formula(&cell_formula(tokens), &[], &[], &encoding, biff, anchor).unwrap()
    }

    /// Get the name of sheet `itab` of the last of `sup_books`, each given as a
    /// path and sheet names, in a workbook with the sheet `Data`.
    fn sup_book_sheet_name(sup_books: &[(&str, &[&str])], itab: i16) -> String {
        let encoding = XlsEncoding::from_codepage(1200).unwrap();
        let sup_books = sup_books
            .iter()
            .map(|(path, names)| {
                let mut data = (names.len() as u16).to_le_bytes().to_vec();
                for s in std::iter::once(path).chain(*names) {
                    data.extend((s.len() as u16).to_le_bytes());
                    data.push(0); // Compressed characters.
                    data.extend(s.as_bytes());
                }
                let record = Record {
                    typ: 0x01AE,
                    data: &data,
                    cont: Vec::new(),
                };
                parse_sup_book(&record, &encoding).unwrap()
            })
            .collect::<Vec<_>>();
        let xti = Xti {
            isup_book: sup_books.len() as u16 - 1,
            itab_first: itab,
            _itab_last: itab,
        };
        xti_sheet_name(&xti, &sup_books, &[(0, "Data".to_string())])
    }

    #[test]
    fn test_xls_sup_book_numbers() {
        // Test that an unused link (a space) and a link to the same sheet (NUL)
        // aren't numbered as other workbooks.
        let book = ("Book.xls", &["Q1"][..]);
        assert_eq!(sup_book_sheet_name(&[book], 0), "'[1]Q1'");
        assert_eq!(
            sup_book_sheet_name(&[(" ", &[]), ("\0", &[]), book], 0),
            "'[1]Q1'"
        );
        assert_eq!(sup_book_sheet_name(&[book, book], 0), "'[2]Q1'");

        assert_eq!(sup_book_sheet_name(&[(" ", &[])], 0), "#REF");
        assert_eq!(sup_book_sheet_name(&[("\0", &[])], -2), "#REF");
    }

    #[test]
    fn test_xls_sup_book_long_sheet_name() {
        // Test that a sheet name over 255 characters is ignored, and that the
        // sheets after it keep their names.
        let max = "a".repeat(255);
        let long = "a".repeat(256);
        let books = [("Book.xls", &[&*max, &*long, "Q3"][..])];
        assert_eq!(sup_book_sheet_name(&books, 0), format!("[1]{max}"));
        assert_eq!(sup_book_sheet_name(&books, 1), "#REF");
        assert_eq!(sup_book_sheet_name(&books, 2), "'[1]Q3'");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_relative_offsets() {
        // Test that PtgRefN relative offsets are applied to the anchor cell.
        let anchor = (5, 2); // C6.

        // One row up, same column.
        let token = ptg_ref_n(0x4C, -1, 0, true, true);
        assert_eq!(parse(&token, anchor, Biff::Biff8), "C5");

        // One column left, same row.
        let token = ptg_ref_n(0x4C, 0, -1, true, true);
        assert_eq!(parse(&token, anchor, Biff::Biff8), "B6");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_absolute_components() {
        // Test that absolute PtgRefN components don't depend on the anchor
        // cell.
        let token = ptg_ref_n(0x4C, 0, 0, false, false);
        assert_eq!(parse(&token, (5, 2), Biff::Biff8), "$A$1");
        assert_eq!(parse(&token, (99, 7), Biff::Biff8), "$A$1");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_shifts_with_anchor() {
        // Test that a PtgRefN token gives a different cell for each anchor
        // row, as it does in a shared formula filled down a column.
        let token = ptg_ref_n(0x4C, -1, 0, true, true);
        let formulas: Vec<String> = (5..9)
            .map(|row| parse(&token, (row, 2), Biff::Biff8))
            .collect();
        assert_eq!(formulas, ["C5", "C6", "C7", "C8"]);
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_biff8_column_offset() {
        // Test that BIFF8 PtgRefN and PtgAreaN column offsets are read as 8
        // bits wide. Read as 14 bits, as in XLSB, an offset of -1 written as
        // 0xFF would be +255.
        let token = ptg_ref_n(0x4C, 0, -1, true, true);
        assert_eq!(parse(&token, (0, 1), Biff::Biff8), "A1");

        // PtgAreaN: rwFirst(2) rwLast(2) colFirst(2) colLast(2), all relative.
        // At J38 this is the B38:I38 in =SUM(B38:I38).
        let relative = ROW_RELATIVE | COL_RELATIVE;
        let mut token = vec![0x4D];
        token.extend_from_slice(&0u16.to_le_bytes()); // Same row.
        token.extend_from_slice(&0u16.to_le_bytes()); // Same row.
        token.extend_from_slice(&(relative | 0x00F8).to_le_bytes()); // -8.
        token.extend_from_slice(&(relative | 0x00FF).to_le_bytes()); // -1.
        assert_eq!(parse(&token, (37, 9), Biff::Biff8), "B38:I38");
    }

    #[test]
    fn test_parse_formula_biff8_relative_flags() {
        // Test that the BIFF8 relative flags are read as 0x4000 for the column
        // and 0x8000 for the row. The tokens are written out as bytes, rather
        // than with the helpers, so that they don't share the flag constants
        // with the code under test.

        // PtgRef to C2 (rw 1, col 2), once for each flag combination.
        let cases = [(0xC0, "C2"), (0x00, "$C$2"), (0x40, "C$2"), (0x80, "$C2")];
        for (flags, expected) in cases {
            let token = [0x44, 0x01, 0x00, 0x02, flags];
            assert_eq!(parse(&token, (0, 0), Biff::Biff8), expected);
        }

        // PtgArea $A2:B$3, whose corners have opposite flags.
        let token = [0x25, 0x01, 0x00, 0x02, 0x00, 0x00, 0x80, 0x01, 0x40];
        assert_eq!(parse(&token, (0, 0), Biff::Biff8), "$A2:B$3");

        // PtgRefN to an absolute column A and one row up, at C6.
        let token = [0x4C, 0xFF, 0xFF, 0x00, 0x80];
        assert_eq!(parse(&token, (5, 2), Biff::Biff8), "$A5");

        // PtgRefN to an absolute row 1 and one column left, at C6.
        let token = [0x4C, 0x00, 0x00, 0xFF, 0x40];
        assert_eq!(parse(&token, (5, 2), Biff::Biff8), "B$1");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_offsets_wrap() {
        // Test that PtgRefN offsets that run off the sheet wrap around it.

        // One row up and one column left of A1 is the last cell of the sheet.
        let token = ptg_ref_n(0x4C, -1, -1, true, true);
        assert_eq!(parse(&token, (0, 0), Biff::Biff8), "IV65536");

        // One row down and one column right of the last cell is A1.
        let token = ptg_ref_n(0x4C, 1, 1, true, true);
        assert_eq!(parse(&token, (65535, 255), Biff::Biff8), "A1");

        // BIFF2-5 sheets have 16,384 rows.
        let token = ptg_ref_n_biff5(-1, 0);
        assert_eq!(parse(&token, (0, 2), Biff::Biff5), "C16384");
    }

    #[test]
    fn test_parse_formula_ptg_ref_n_biff5_layout() {
        // Test that a BIFF5 PtgRefN is read with the relative flags in its
        // row field and a one byte column.
        let token = ptg_ref_n_biff5(-1, 0);
        assert_eq!(parse(&token, (5, 2), Biff::Biff5), "C5");
    }

    #[test]
    fn test_read_ref_n_truncated_token() {
        // Test that truncated PtgRefN and PtgAreaN operands return an error.
        assert!(read_ref_n(&[0; 2], (0, 0), true).is_err());
        assert!(read_ref_n(&[0; 3], (0, 0), false).is_err());
        assert!(read_area_n(&[0; 5], (0, 0), true).is_err());
        assert!(read_area_n(&[0; 7], (0, 0), false).is_err());
    }

    #[test]
    fn test_parse_formula_comparison_operators() {
        // Test that the comparison operator tokens are written with the right
        // symbols. MS-XLS assigns PtgGe = 0x0C and PtgGt = 0x0D.
        let lhs = ptg_ref_n(0x4C, 0, 0, true, true);
        let rhs = ptg_ref_n(0x4C, -1, 0, true, true);
        let formula_with = |operator: u8| {
            let mut tokens = lhs.clone();
            tokens.extend_from_slice(&rhs);
            tokens.push(operator);
            parse(&tokens, (5, 2), Biff::Biff8)
        };
        assert_eq!(formula_with(0x0C), "C6>=C5");
        assert_eq!(formula_with(0x0D), "C6>C5");
        assert_eq!(formula_with(0x09), "C6<C5");
        assert_eq!(formula_with(0x0A), "C6<=C5");
        assert_eq!(formula_with(0x0B), "C6=C5");
        assert_eq!(formula_with(0x0E), "C6<>C5");
    }

    #[test]
    fn test_parse_ref_u() {
        // Test that a RefU range is read with one byte columns, and that a
        // record too short for it is rejected.
        let range = [0x00, 0x00, 0x03, 0x00, 0x01, 0x01];
        let dims = parse_ref_u(&range).unwrap();
        assert_eq!((dims.start, dims.end), ((0, 1), (3, 1)));
        assert!(parse_ref_u(&range[..5]).is_none());
    }

    #[test]
    fn test_parse_shared_formula() {
        // Test that ShrFmla and Array records are split into their range and
        // formula, and that records with no formula are rejected.
        let range = [0x01, 0x00, 0x04, 0x00, 0x02, 0x02];
        let formula = [0x03, 0x00, 0x4C, 0x00, 0x00];

        // ShrFmla: RefU(6) unused(1) cUse(1), then the formula.
        let mut shared = range.to_vec();
        shared.extend_from_slice(&[0x00, 0x05]);
        shared.extend_from_slice(&formula);
        let (dims, rgce) = parse_shared_formula(&shared, 8).unwrap();
        assert_eq!((dims.start, dims.end), ((1, 2), (4, 2)));
        assert_eq!(rgce, formula);

        // Array: RefU(6) flags(2) chn(4), then the formula.
        let mut array = range.to_vec();
        array.extend_from_slice(&[0x00; 6]);
        array.extend_from_slice(&formula);
        let (dims, rgce) = parse_shared_formula(&array, 12).unwrap();
        assert_eq!((dims.start, dims.end), ((1, 2), (4, 2)));
        assert_eq!(rgce, formula);

        // Too short for the range, and no formula after the offset.
        assert!(parse_shared_formula(&range[..5], 8).is_none());
        assert!(parse_shared_formula(&shared[..8], 8).is_none());
    }

    #[test]
    fn test_is_shared_formula_cell() {
        // Test that a formula with a lone PtgExp is recognized as a shared
        // formula cell.
        let ptg_exp = [0x01, 0x09, 0x00, 0x0C, 0x00];
        assert!(is_shared_formula_cell(&cell_formula(&ptg_exp)));

        // An ordinary reference isn't a shared formula cell.
        let token = ptg_ref_n(0x4C, 0, 0, true, true);
        assert!(!is_shared_formula_cell(&cell_formula(&token)));

        // An empty formula, and an empty token stream.
        assert!(!is_shared_formula_cell(&[]));
        assert!(!is_shared_formula_cell(&[0x00, 0x00]));
    }

    #[test]
    fn test_xls_rich_extended_string_truncated_header() {
        // Test that a rich or extended SST string with truncated optional
        // header fields or a negative cbExtRst returns an error instead of
        // panicking. See issue #847.
        let encoding = XlsEncoding::from_codepage(1200).unwrap();

        // Truncated cRun field (fRichSt = 0x08).
        for (bytes, found) in [(&[1u8, 0, 0x08][..], 0), (&[1u8, 0, 0x08, 0][..], 1)] {
            let mut record = Record {
                typ: 0x00FC,
                data: bytes,
                cont: Vec::new(),
            };
            assert!(matches!(
                read_rich_extended_string(&mut record, &encoding),
                Err(XlsError::Len {
                    typ: "rich extended string",
                    expected: 2,
                    found: actual,
                }) if actual == found
            ));
        }

        // Truncated cbExtRst field (fExtSt = 0x04), both alone and after cRun.
        let truncated_ext: &[(&[u8], usize)] = &[
            (&[1, 0, 0x04], 0),
            (&[1, 0, 0x04, 0, 0, 0], 3),
            (&[1, 0, 0x0C, 0, 0], 0),
            (&[1, 0, 0x0C, 0, 0, 1, 2], 2),
        ];
        for &(bytes, found) in truncated_ext {
            let mut record = Record {
                typ: 0x00FC,
                data: bytes,
                cont: Vec::new(),
            };
            assert!(matches!(
                read_rich_extended_string(&mut record, &encoding),
                Err(XlsError::Len {
                    typ: "rich extended string",
                    expected: 4,
                    found: actual,
                }) if actual == found
            ));
        }

        // Negative cbExtRst values are rejected without sign-extension.
        for neg in [-1i32, i32::MIN] {
            let mut bytes = vec![1, 0, 0x04];
            bytes.extend_from_slice(&neg.to_le_bytes());
            bytes.push(b'A');
            let mut record = Record {
                typ: 0x00FC,
                data: &bytes,
                cont: Vec::new(),
            };
            assert!(matches!(
                read_rich_extended_string(&mut record, &encoding),
                Err(XlsError::ContinueRecordTooShort)
            ));
        }

        // A well-formed rich extended string still decodes and skips trailing data.
        let valid = [
            2, 0, 0x0C, // cch = 2, fRichSt | fExtSt.
            1, 0, // cRun = 1 (4 bytes).
            2, 0, 0, 0, // cbExtRst = 2 (2 bytes).
            b'o', b'k', // rgb ("ok").
            0, 0, 0, 0, // rgRun (4 bytes).
            0, 0, // ExtRst (2 bytes).
        ];
        let mut record = Record {
            typ: 0x00FC,
            data: &valid,
            cont: Vec::new(),
        };
        assert_eq!(
            read_rich_extended_string(&mut record, &encoding).unwrap(),
            "ok"
        );
        assert!(record.data.is_empty());
    }

    #[test]
    fn test_xls_dbcs_continue_edge_cases() {
        // Test that an empty CONTINUE record, a flag-only CONTINUE record, and
        // an odd trailing byte in UTF-16LE string data return an error or
        // finish cleanly without panicking or looping. See issue #847.
        let encoding = XlsEncoding::from_codepage(1200).unwrap();

        // Zero-byte CONTINUE record while characters remain.
        let mut record = Record {
            typ: 0x00FC,
            data: b"ab",
            cont: vec![&[]],
        };
        assert!(matches!(
            read_dbcs(&encoding, 4, &mut record, false),
            Err(XlsError::ContinueRecordTooShort)
        ));

        // One-byte flag-only CONTINUE record with no following data.
        let mut record = Record {
            typ: 0x00FC,
            data: b"ab",
            cont: vec![&[0x00]],
        };
        assert!(matches!(
            read_dbcs(&encoding, 4, &mut record, false),
            Err(XlsError::EoStream("dbcs"))
        ));

        // One-byte flag-only CONTINUE record followed by a valid CONTINUE record.
        let mut record = Record {
            typ: 0x00FC,
            data: b"ab",
            cont: vec![&[0x00], &[0x00, b'c', b'd']],
        };
        assert_eq!(read_dbcs(&encoding, 4, &mut record, false).unwrap(), "abcd");

        // Odd trailing byte in UTF-16LE data with no CONTINUE record.
        let mut record = Record {
            typ: 0x00FC,
            data: &[b'A', 0x00, b'B'],
            cont: Vec::new(),
        };
        assert!(matches!(
            read_dbcs(&encoding, 2, &mut record, true),
            Err(XlsError::EoStream("dbcs"))
        ));

        // Odd trailing byte in a UTF-16LE CONTINUE record (flag byte + 1 byte).
        let mut record = Record {
            typ: 0x00FC,
            data: &[b'A', 0x00],
            cont: vec![&[0x01, b'B']],
        };
        assert!(matches!(
            read_dbcs(&encoding, 2, &mut record, true),
            Err(XlsError::EoStream("dbcs"))
        ));
    }

    #[test]
    fn test_xls_dbcs_split_surrogate_pair() {
        // Test that a surrogate pair split over two records is read as one
        // character, and that unpaired surrogates are still replaced.
        let encoding = XlsEncoding::from_codepage(1200).unwrap();
        let cases: [(&[u8], &[u8], usize, &str); 5] = [
            // The pair D83D DE00, with and without text around it.
            (&[0x3D, 0xD8], &[1, 0x00, 0xDE], 2, "\u{1F600}"),
            (
                &[b'a', 0, 0x3D, 0xD8],
                &[1, 0x00, 0xDE, b'b', 0],
                4,
                "a\u{1F600}b",
            ),
            // A first half followed by another character or by compressed text.
            (&[0x3D, 0xD8], &[1, b'b', 0], 2, "\u{FFFD}b"),
            (&[0x3D, 0xD8], &[0, b'b', b'c'], 3, "\u{FFFD}bc"),
            // A second half without a first half.
            (&[b'a', 0], &[1, 0x00, 0xDE], 2, "a\u{FFFD}"),
        ];

        for (data, cont, len, expected) in cases {
            let mut record = Record {
                typ: 0x00FC,
                data,
                cont: vec![cont],
            };
            let s = read_dbcs(&encoding, len, &mut record, true).unwrap();
            assert_eq!(s, expected);
            assert!(record.data.is_empty());
        }
    }

    #[test]
    fn test_xls_mul_rk_bounds() {
        // Test that MulRk records with inverted column bounds or a full u16
        // column range return a length error instead of overflowing, while
        // valid records still parse. See issue #847.
        let mut cells = Vec::new();

        // Inverted column bounds: col_first = 5, col_last = 2 (12-byte record).
        let inverted = [0, 0, 5, 0, 0, 0, 0x06, 0, 0, 0, 2, 0];
        assert!(matches!(
            parse_mul_rk(&inverted, &mut cells, &[], false),
            Err(XlsError::Len {
                typ: "MulRk column",
                expected: 5,
                found: 2,
            })
        ));
        assert!(cells.is_empty());

        // Adjacent inverted bounds: col_first = 1, col_last = 0 (6-byte record).
        let adjacent_inverted = [0, 0, 1, 0, 0, 0];
        assert!(matches!(
            parse_mul_rk(&adjacent_inverted, &mut cells, &[], false),
            Err(XlsError::Len {
                typ: "MulRk column",
                expected: 1,
                found: 0,
            })
        ));
        assert!(cells.is_empty());

        // Full u16 column range: col_first = 0, col_last = u16::MAX (6-byte record).
        let full_range = [0, 0, 0, 0, 0xFF, 0xFF];
        assert!(matches!(
            parse_mul_rk(&full_range, &mut cells, &[], false),
            Err(XlsError::Len {
                typ: "rk",
                expected: 393_222,
                found: 6,
            })
        ));
        assert!(cells.is_empty());

        // Record shorter than the fixed 6-byte header.
        assert!(matches!(
            parse_mul_rk(&[0, 0, 0, 0], &mut cells, &[], false),
            Err(XlsError::Len {
                typ: "rk",
                expected: 6,
                found: 4,
            })
        ));

        // Valid two-cell MulRk record: row 0, cols 0..=1, values 42 and 43.
        let mut valid = Vec::new();
        valid.extend_from_slice(&0u16.to_le_bytes());
        valid.extend_from_slice(&0u16.to_le_bytes());
        valid.extend_from_slice(&0u16.to_le_bytes());
        valid.extend_from_slice(&((42u32 << 2) | 0x02).to_le_bytes());
        valid.extend_from_slice(&0u16.to_le_bytes());
        valid.extend_from_slice(&((43u32 << 2) | 0x02).to_le_bytes());
        valid.extend_from_slice(&1u16.to_le_bytes());
        parse_mul_rk(&valid, &mut cells, &[], false).unwrap();
        assert_eq!(cells.len(), 2);
        assert_eq!(cells[0].get_position(), (0, 0));
        assert_eq!(cells[0].get_value(), &Data::Int(42));
        assert_eq!(cells[1].get_position(), (0, 1));
        assert_eq!(cells[1].get_value(), &Data::Int(43));
    }

    #[test]
    fn test_xls_parse_defined_name_formula() {
        // Test that defined name formulas parse multi-token expressions,
        // relative flags on 3D references (BIFF8 and BIFF5), empty formulas,
        // unsupported tokens, formulas that can't be decoded, references to
        // other names, and truncated tokens. See issue #919.
        let encoding = XlsEncoding::from_codepage(1200).unwrap();
        let sheets = vec!["Main".to_string()];

        // BIFF8 sum: Main!$C$2+Main!$C$3.
        let sum_rgce = [
            0x3a, 0x00, 0x00, 0x01, 0x00, 0x02, 0x00, // Main!$C$2
            0x3a, 0x00, 0x00, 0x02, 0x00, 0x02, 0x00, // Main!$C$3
            0x03, // PtgAdd
        ];
        assert_eq!(
            parse_defined_name_formula(&sum_rgce, &sheets, &[], &encoding, Biff::Biff8).unwrap(),
            "Main!$C$2+Main!$C$3"
        );

        // BIFF8 PtgRef3d relative flag combinations for Main!C2.
        for (flags, expected) in [
            (0x00, "Main!$C$2"),
            (0xC0, "Main!C2"),
            (0x40, "Main!C$2"),
            (0x80, "Main!$C2"),
        ] {
            let rgce = [0x3a, 0x00, 0x00, 0x01, 0x00, 0x02, flags];
            assert_eq!(
                parse_defined_name_formula(&rgce, &sheets, &[], &encoding, Biff::Biff8).unwrap(),
                expected
            );
        }

        // BIFF5 PtgRef3d with relative row and column flags (Main!C2).
        let biff5_rel = [
            0x3a, 0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0, 0x00, 0x00, 0x00, 0x00, 0x01, 0xc0, 0x02,
        ];
        assert_eq!(
            parse_defined_name_formula(&biff5_rel, &sheets, &[], &encoding, Biff::Biff5).unwrap(),
            "Main!C2"
        );

        // Empty formula and unrecognized token fallbacks.
        assert_eq!(
            parse_defined_name_formula(&[], &sheets, &[], &encoding, Biff::Biff8).unwrap(),
            "empty rgce"
        );
        assert_eq!(
            parse_defined_name_formula(&[0xff], &sheets, &[], &encoding, Biff::Biff8).unwrap(),
            "Unsupported ptg: ff"
        );

        // A formula that can't be decoded, such as one that starts with a
        // PtgAttrSpace, is returned as text.
        assert_eq!(
            parse_defined_name_formula(
                &[0x19, 0x40, 0x00, 0x01],
                &sheets,
                &[],
                &encoding,
                Biff::Biff8
            )
            .unwrap(),
            "Unrecognised formula: StackLen"
        );

        // A PtgName refers to the name by its one-based index.
        let names = vec![
            ("first".to_string(), String::new()),
            ("second".to_string(), String::new()),
        ];
        assert_eq!(
            parse_defined_name_formula(
                &[0x23, 2, 0, 0, 0],
                &sheets,
                &names,
                &encoding,
                Biff::Biff8
            )
            .unwrap(),
            "second"
        );

        // Truncated BIFF8 PtgRef3d returns XlsError::Len.
        assert!(matches!(
            parse_defined_name_formula(&[0x3a, 0x00, 0x00], &sheets, &[], &encoding, Biff::Biff8),
            Err(XlsError::Len { .. })
        ));
    }
}
