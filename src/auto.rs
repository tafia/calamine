// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

//! A module to convert file extension to reader

use crate::errors::Error;
use crate::vba::VbaProject;
#[cfg(feature = "picture")]
use crate::Picture;
use crate::{
    open_workbook, open_workbook_from_rs, Data, DataRef, HeaderRow, Metadata, Ods, Range, Reader,
    ReaderRef, StyleRange, WorkbookProperties, Xls, Xlsb, Xlsx,
};

use std::fs::File;
use std::io::BufReader;
use std::path::Path;

/// A wrapper over all sheets when the file type is not known at static time
pub enum Sheets<RS> {
    /// Xls reader
    Xls(Xls<RS>),
    /// Xlsx reader
    Xlsx(Xlsx<RS>),
    /// Xlsb reader
    Xlsb(Xlsb<RS>),
    /// Ods reader
    Ods(Ods<RS>),
}

impl<RS: std::io::Read + std::io::Seek> Sheets<RS> {
    /// Get the workbook document properties.
    ///
    /// Read the document properties, such as the creator, title, application
    /// and company, into a [`WorkbookProperties`] struct. Missing fields are
    /// returned as `None`.
    ///
    /// Document properties are supported for the [`Xls`], [`Xlsx`], [`Xlsb`]
    /// and [`Ods`] readers.
    ///
    /// See [`Xlsx::workbook_properties()`] for an example.
    ///
    pub fn workbook_properties(&mut self) -> Result<WorkbookProperties, Error> {
        match self {
            Sheets::Xlsx(e) => e.workbook_properties().map_err(Error::Xlsx),
            Sheets::Xlsb(e) => e.workbook_properties().map_err(Error::Xlsb),
            Sheets::Xls(e) => e.workbook_properties().map_err(Error::Xls),
            Sheets::Ods(e) => e.workbook_properties().map_err(Error::Ods),
        }
    }
}

/// Opens a workbook and define the file type at runtime.
///
/// Whenever possible use the statically known `open_workbook` function instead.
///
/// The file format is derived from the file extension: `xls` and `xla` open
/// as [`Xls`], `xlsx`, `xlsm`, and `xlam` open as [`Xlsx`], `xlsb` opens as
/// [`Xlsb`], and `ods` opens as [`Ods`]. When the extension is missing or
/// unknown, each supported format is tried in turn until one succeeds or an
/// error is returned.
///
/// # Parameters
///
/// - `path`: Path to the workbook file.
///
/// # Errors
///
/// - [`Error::Xls`], [`Error::Xlsx`], [`Error::Xlsb`], or [`Error::Ods`] when
///   the file extension selects that reader, but the file cannot be opened
///   or parsed as the format. The wrapped format error carries the detail, for
///   example an I/O error when the file does not exist.
/// - [`Error::Msg`] when the extension is missing or unknown and the file
///   cannot be opened by any of the supported readers.
///
/// # Examples
///
/// ```
/// # use calamine::{open_workbook_auto, Error, Sheets};
/// #
/// # fn main() -> Result<(), Error> {
///     // The reader type is detected at runtime, from the file extension.
///     for path in [
///         "tests/any_sheets.xls",
///         "tests/any_sheets.xlsx",
///         "tests/any_sheets.xlsb",
///         "tests/any_sheets.ods",
///     ] {
///         let workbook = open_workbook_auto(path)?;
///
///         let reader = match workbook {
///             Sheets::Xls(_) => "Xls",
///             Sheets::Xlsx(_) => "Xlsx",
///             Sheets::Xlsb(_) => "Xlsb",
///             Sheets::Ods(_) => "Ods",
///         };
///         println!("{path} -> {reader}");
/// #     }
/// #     Ok(())
/// # }
/// ```
pub fn open_workbook_auto<P>(path: P) -> Result<Sheets<BufReader<File>>, Error>
where
    P: AsRef<Path>,
{
    let path = path.as_ref();
    Ok(match path.extension().and_then(|e| e.to_str()) {
        Some("xls" | "xla") => Sheets::Xls(open_workbook(path).map_err(Error::Xls)?),
        Some("xlsx" | "xlsm" | "xlam") => Sheets::Xlsx(open_workbook(path).map_err(Error::Xlsx)?),
        Some("xlsb") => Sheets::Xlsb(open_workbook(path).map_err(Error::Xlsb)?),
        Some("ods") => Sheets::Ods(open_workbook(path).map_err(Error::Ods)?),
        _ => {
            if let Ok(ret) = open_workbook::<Xls<_>, _>(path) {
                return Ok(Sheets::Xls(ret));
            } else if let Ok(ret) = open_workbook::<Xlsx<_>, _>(path) {
                return Ok(Sheets::Xlsx(ret));
            } else if let Ok(ret) = open_workbook::<Xlsb<_>, _>(path) {
                return Ok(Sheets::Xlsb(ret));
            } else if let Ok(ret) = open_workbook::<Ods<_>, _>(path) {
                return Ok(Sheets::Ods(ret));
            } else {
                return Err(Error::Msg("Cannot detect file format"));
            };
        }
    })
}

/// Opens a workbook from the given bytes.
///
/// Whenever possible use the statically known `open_workbook_from_rs` function
/// instead.
///
/// The file format cannot be inferred from a file extension here, so each
/// supported format is tried in turn until one succeeds or an error is
/// returned.
///
/// # Parameters
///
/// - `data`: A reader over the workbook bytes
///
/// # Errors
///
/// - [`Error::Msg`] when the data cannot be parsed as any of the supported
///   file formats.
///
/// # Examples
///
/// ```
/// # use calamine::{open_workbook_auto_from_rs, Data, Error, Reader};
/// # use std::io::Cursor;
/// #
/// # fn main() -> Result<(), Error> {
///     // Read a workbook file into an in-memory buffer. In a real application
///     // the buffer could come from a network download.
///     let bytes: Vec<u8> = std::fs::read("tests/temperature.xlsx")?;
///
///     // Open an in-memory workbook, detecting the file type at runtime.
///     let mut workbook = open_workbook_auto_from_rs(Cursor::new(bytes))?;
///     let range = workbook.worksheet_range("Sheet1")?;
///
///     let first_row: Vec<Data> = range.rows().next().unwrap().to_vec();
///     println!("first row: {first_row:?}");
/// #
/// #     assert_eq!(first_row, [Data::from("label"), Data::from("value")]);
/// #     Ok(())
/// # }
/// ```
///
/// Output:
///
/// ```text
/// first row: [String("label"), String("value")]
/// ```
///
pub fn open_workbook_auto_from_rs<RS>(data: RS) -> Result<Sheets<RS>, Error>
where
    RS: std::io::Read + std::io::Seek + Clone,
{
    if let Ok(ret) = open_workbook_from_rs::<Xls<RS>, RS>(data.clone()) {
        Ok(Sheets::Xls(ret))
    } else if let Ok(ret) = open_workbook_from_rs::<Xlsx<RS>, RS>(data.clone()) {
        Ok(Sheets::Xlsx(ret))
    } else if let Ok(ret) = open_workbook_from_rs::<Xlsb<RS>, RS>(data.clone()) {
        Ok(Sheets::Xlsb(ret))
    } else if let Ok(ret) = open_workbook_from_rs::<Ods<RS>, RS>(data) {
        Ok(Sheets::Ods(ret))
    } else {
        Err(Error::Msg("Cannot detect file format"))
    }
}

impl<RS> Reader<RS> for Sheets<RS>
where
    RS: std::io::Read + std::io::Seek,
{
    type Error = Error;

    /// Creates a new instance.
    fn new(_reader: RS) -> Result<Self, Self::Error> {
        Err(Error::Msg("Sheets must be created from a Path"))
    }

    fn with_header_row(&mut self, header_row: HeaderRow) -> &mut Self {
        match self {
            Sheets::Xls(e) => {
                e.with_header_row(header_row);
            }
            Sheets::Xlsx(e) => {
                e.with_header_row(header_row);
            }
            Sheets::Xlsb(e) => {
                e.with_header_row(header_row);
            }
            Sheets::Ods(e) => {
                e.with_header_row(header_row);
            }
        }
        self
    }

    /// Gets `VbaProject`
    fn vba_project(&mut self) -> Result<Option<VbaProject>, Self::Error> {
        match self {
            Sheets::Xls(e) => e.vba_project().map_err(Error::Xls),
            Sheets::Xlsx(e) => e.vba_project().map_err(Error::Xlsx),
            Sheets::Xlsb(e) => e.vba_project().map_err(Error::Xlsb),
            Sheets::Ods(e) => e.vba_project().map_err(Error::Ods),
        }
    }

    /// Initialize
    fn metadata(&self) -> &Metadata {
        match self {
            Sheets::Xls(e) => e.metadata(),
            Sheets::Xlsx(e) => e.metadata(),
            Sheets::Xlsb(e) => e.metadata(),
            Sheets::Ods(e) => e.metadata(),
        }
    }

    /// Read worksheet data in corresponding worksheet path
    fn worksheet_range(&mut self, name: &str) -> Result<Range<Data>, Self::Error> {
        match self {
            Sheets::Xls(e) => e.worksheet_range(name).map_err(Error::Xls),
            Sheets::Xlsx(e) => e.worksheet_range(name).map_err(Error::Xlsx),
            Sheets::Xlsb(e) => e.worksheet_range(name).map_err(Error::Xlsb),
            Sheets::Ods(e) => e.worksheet_range(name).map_err(Error::Ods),
        }
    }

    /// Read worksheet formula in corresponding worksheet path
    fn worksheet_formula(&mut self, name: &str) -> Result<Range<String>, Self::Error> {
        match self {
            Sheets::Xls(e) => e.worksheet_formula(name).map_err(Error::Xls),
            Sheets::Xlsx(e) => e.worksheet_formula(name).map_err(Error::Xlsx),
            Sheets::Xlsb(e) => e.worksheet_formula(name).map_err(Error::Xlsb),
            Sheets::Ods(e) => e.worksheet_formula(name).map_err(Error::Ods),
        }
    }

    /// Get the cell styles for the worksheet with the given name.
    fn worksheet_style(&mut self, name: &str) -> Result<StyleRange, Self::Error> {
        match self {
            Sheets::Xls(e) => e.worksheet_style(name).map_err(Error::Xls),
            Sheets::Xlsx(e) => e.worksheet_style(name).map_err(Error::Xlsx),
            Sheets::Xlsb(e) => e.worksheet_style(name).map_err(Error::Xlsb),
            Sheets::Ods(e) => e.worksheet_style(name).map_err(Error::Ods),
        }
    }

    fn worksheets(&mut self) -> Vec<(String, Range<Data>)> {
        match self {
            Sheets::Xls(e) => e.worksheets(),
            Sheets::Xlsx(e) => e.worksheets(),
            Sheets::Xlsb(e) => e.worksheets(),
            Sheets::Ods(e) => e.worksheets(),
        }
    }

    #[cfg(feature = "picture")]
    fn pictures(&self) -> Option<Vec<(String, Vec<u8>)>> {
        match self {
            Sheets::Xls(e) => e.pictures(),
            Sheets::Xlsx(e) => e.pictures(),
            Sheets::Xlsb(e) => e.pictures(),
            Sheets::Ods(e) => e.pictures(),
        }
    }

    #[cfg(feature = "picture")]
    fn pictures_with_metadata(&self) -> Vec<Picture> {
        match self {
            Sheets::Xls(e) => e.pictures_with_metadata(),
            Sheets::Xlsx(e) => e.pictures_with_metadata(),
            Sheets::Xlsb(e) => e.pictures_with_metadata(),
            Sheets::Ods(e) => e.pictures_with_metadata(),
        }
    }
}

impl<RS> ReaderRef<RS> for Sheets<RS>
where
    RS: std::io::Read + std::io::Seek,
{
    fn worksheet_range_ref<'a>(
        &'a mut self,
        name: &str,
    ) -> Result<Range<DataRef<'a>>, Self::Error> {
        match self {
            Sheets::Xlsx(e) => e.worksheet_range_ref(name).map_err(Error::Xlsx),
            Sheets::Xlsb(e) => e.worksheet_range_ref(name).map_err(Error::Xlsb),
            Sheets::Xls(_) => unimplemented!(),
            Sheets::Ods(_) => unimplemented!(),
        }
    }
}
