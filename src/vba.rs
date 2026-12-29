// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

//! Parse vbaProject.bin file
//!
//! Transcription from [`OfficeParser`].
//!
//! [`OfficeParser`]: https://github.com/unixfreak0037/officeparser/blob/master/officeparser.py

use std::collections::BTreeMap;
use std::io::{Read, Seek};
use std::path::PathBuf;

use byteorder::{LittleEndian, ReadBytesExt};
use cfb::CompoundFile;
use log::{debug, log_enabled, warn, Level};

use crate::cfb::{CfbError, XlsEncoding};
use crate::utils::read_u16;

/// An enum for VBA specific errors.
#[derive(Debug)]
#[non_exhaustive]
pub enum VbaError {
    /// An error when reading the compound file container of an XLS file or a
    /// VBA project.
    Cfb(crate::cfb::CfbError),

    /// A wrapper for a variety of [`std::io::Error`] errors such as file
    /// permissions when reading a file. This can be caused by a non-existent
    /// file or parent directory or, commonly on Windows, if the file is already
    /// open in Excel.
    Io(std::io::Error),

    /// Module not found.
    ModuleNotFound(String),

    /// Unknown value for a data type.
    Unknown {
        /// The data type.
        typ: &'static str,

        /// The value found.
        val: u16,
    },

    /// Invalid library id format.
    LibId,

    /// Invalid record id.
    InvalidRecordId {
        /// The expected record id.
        expected: u16,

        /// The record id found.
        found: u16,
    },
}

from_err!(crate::cfb::CfbError, VbaError, Cfb);
from_err!(std::io::Error, VbaError, Io);

impl std::fmt::Display for VbaError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            VbaError::Io(e) => write!(f, "I/O error: {e}"),
            VbaError::Cfb(e) => write!(f, "Cfb error: {e}"),

            VbaError::ModuleNotFound(e) => write!(f, "Cannot find module '{e}'"),
            VbaError::Unknown { typ, val } => write!(f, "Unknown {typ} '{val:X}'"),
            VbaError::LibId => write!(f, "Unexpected libid format"),
            VbaError::InvalidRecordId { expected, found } => write!(
                f,
                "Invalid record id: expecting {expected:X} found {found:X}"
            ),
        }
    }
}

impl std::error::Error for VbaError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            VbaError::Io(e) => Some(e),
            VbaError::Cfb(e) => Some(e),
            _ => None,
        }
    }
}

// Map an error from the cfb crate. A malformed container is a Cfb error, a
// genuine I/O failure stays an I/O error.
fn cfb_err(e: std::io::Error) -> VbaError {
    match CfbError::from_crate(e) {
        Ok(cfb) => VbaError::Cfb(cfb),
        Err(io) => VbaError::Io(io),
    }
}

// Map an error when  opening a cfb stream. A missing stream is reported by
// name, anything else goes through `cfb_err()`.
fn stream_err(e: std::io::Error, name: &str) -> VbaError {
    match e.kind() {
        std::io::ErrorKind::NotFound => VbaError::Cfb(CfbError::StreamNotFound(name.to_string())),
        _ => cfb_err(e),
    }
}

/// A struct for managing VBA reading
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct VbaProject {
    references: Vec<Reference>,
    modules: BTreeMap<String, Vec<u8>>,
    encoding: XlsEncoding,
}

impl VbaProject {
    /// Create a new `VbaProject` from a compound file.
    ///
    /// The reader can be a `vbaProject.bin` part from an xlsm/xlsb file or a
    /// full xls file, given as any type `RS` that implements the [`Read`]
    /// and [`Seek`] traits. The project is found at `VBA/dir` or
    /// `_VBA_PROJECT_CUR/VBA/dir` respectively.
    ///
    /// Most users do not need to call this directly. The `vba_project()`
    /// method of the file readers extracts the VBA project from a workbook.
    ///
    /// # Parameters
    ///
    /// - `r`: The reader with the compound file data.
    ///
    /// # Errors
    ///
    /// - [`VbaError::Cfb`] if the data is not a valid compound file or does
    ///   not contain a VBA project.
    /// - [`VbaError::Io`] if reading from `r` fails.
    ///
    /// # Examples
    ///
    /// ```
    /// # use calamine::{vba::VbaProject, Error};
    /// # use std::fs::File;
    /// #
    /// # fn main() -> Result<(), Error> {
    ///     let path = "tests/vba.xls";
    ///
    ///     // Read the VBA project directly from an xls compound file.
    ///     let mut file = File::open(path)?;
    ///     let vba = VbaProject::new(&mut file)?;
    ///
    ///     // List the modules it contains.
    ///     println!("modules: {:?}", vba.get_module_names());
    /// #     assert_eq!(
    /// #         vba.get_module_names(),
    /// #         vec!["Sheet1", "Sheet2", "Sheet3", "ThisWorkbook", "testVBA"]
    /// #     );
    /// #
    /// #     Ok(())
    /// # }
    /// ```
    ///
    /// Output:
    ///
    /// ```text
    /// modules: ["Sheet1", "Sheet2", "Sheet3", "ThisWorkbook", "testVBA"]
    /// ```
    ///
    pub fn new<RS: Read + Seek>(r: &mut RS) -> Result<VbaProject, VbaError> {
        let mut cfb = CompoundFile::open(r).map_err(cfb_err)?;

        // Read the VBA/dir stream in the vbaProject CFB file. Its location is
        // different in the xlsm and xls files.
        let mut stream = cfb
            .open_stream("VBA/dir") // xlsm.
            .or_else(|_| cfb.open_stream("_VBA_PROJECT_CUR/VBA/dir")) // xls.
            .map_err(|e| stream_err(e, "VBA/dir"))?;

        let mut stream_buf = vec![];
        stream.read_to_end(&mut stream_buf).map_err(cfb_err)?;

        let stream = crate::cfb::decompress_stream(&stream_buf)?;
        let stream = &mut &*stream;

        // read dir information record (not used)
        let encoding = read_dir_information(stream)?;

        // array of REFERENCE records
        let refs = Reference::from_stream(stream, &encoding)?;

        // Get the module metadata.
        let mods: Vec<Module> = read_modules(stream, &encoding)?;

        // Read the module data.
        let mut modules = BTreeMap::new();
        for m in mods {
            // We need to account for different paths in the xlsm/xls VBA streams.
            let mut module_stream = cfb
                .open_stream(format!("VBA/{}", m.stream_name))
                .or_else(|_| cfb.open_stream(format!("_VBA_PROJECT_CUR/VBA/{}", m.stream_name)))
                .map_err(|e| stream_err(e, &m.stream_name))?;

            let mut stream_buf = vec![];
            module_stream
                .read_to_end(&mut stream_buf)
                .map_err(cfb_err)?;

            let data = crate::cfb::decompress_stream(&stream_buf[m.text_offset..])?;
            modules.insert(m.name, data);
        }

        Ok(VbaProject {
            references: refs,
            modules,
            encoding,
        })
    }

    /// Gets the list of `Reference`s
    pub fn get_references(&self) -> &[Reference] {
        &self.references
    }

    /// Gets the list of `Module` names
    pub fn get_module_names(&self) -> Vec<&str> {
        self.modules.keys().map(|k| &**k).collect()
    }

    /// Reads module content and tries to convert to utf8
    ///
    /// While it works most of the time, the modules are MBCS encoded and the
    /// conversion may fail. If this is the case you should revert to
    /// [`get_module_raw()`](Self::get_module_raw) as there is no built in decoding provided in
    /// this crate.
    ///
    /// # Parameters
    ///
    /// - `name`: The name of the VBA module, as listed by
    ///   [`get_module_names()`](Self::get_module_names).
    ///
    /// # Errors
    ///
    /// [`VbaError::ModuleNotFound`] if the project has no module with the
    /// given name.
    ///
    /// # Examples
    /// ```
    /// # use calamine::{open_workbook, Error, Reader, Xlsx};
    /// #
    /// # fn main() -> Result<(), Error> {
    ///     let path = "tests/vba.xlsm";
    ///
    ///     // Extract the VBA project from the workbook.
    ///     let mut xl: Xlsx<_> = open_workbook(path)?;
    ///     let vba = xl.vba_project()?.unwrap();
    ///
    ///     // Read the decoded source of one module.
    ///     let source = vba.get_module("testVBA")?;
    ///     println!("{source}");
    /// #     assert!(source.starts_with("Attribute VB_Name = \"testVBA\""));
    /// #
    /// #     Ok(())
    /// # }
    /// ```
    ///
    /// Output:
    ///
    /// ```text
    /// Attribute VB_Name = "testVBA"
    /// Public Sub test()
    ///     MsgBox "Hello from vba!"
    /// End Sub
    /// ```
    ///
    pub fn get_module(&self, name: &str) -> Result<String, VbaError> {
        debug!("read module {name}");
        let data = self.get_module_raw(name)?;
        Ok(self.encoding.decode_all(data))
    }

    /// Reads module content (MBCS encoded) and output it as-is (binary output)
    ///
    /// Use this instead of [`get_module()`](Self::get_module) when the module
    /// source cannot be converted to UTF-8.
    ///
    /// # Parameters
    ///
    /// - `name`: The name of the VBA module, as listed by
    ///   [`get_module_names()`](Self::get_module_names).
    ///
    /// # Errors
    ///
    /// [`VbaError::ModuleNotFound`] if the project has no module with the
    /// given name.
    ///
    /// # Examples
    ///
    /// ```
    /// # use calamine::{open_workbook, Error, Reader, Xlsx};
    /// #
    /// # fn main() -> Result<(), Error> {
    ///     let path = "tests/vba.xlsm";
    ///
    ///     // Extract the VBA project from the workbook.
    ///     let mut xl: Xlsx<_> = open_workbook(path)?;
    ///     let vba = xl.vba_project()?.unwrap();
    ///
    ///     // Get the raw, still MBCS encoded source of one module.
    ///     let raw = vba.get_module_raw("testVBA")?;
    ///     println!("testVBA is {} bytes of MBCS encoded source", raw.len());
    /// #     assert!(!raw.is_empty());
    /// #
    /// #     Ok(())
    /// # }
    /// ```
    ///
    /// Output:
    ///
    /// ```text
    /// testVBA is 89 bytes of MBCS encoded source
    /// ```
    ///
    pub fn get_module_raw(&self, name: &str) -> Result<&[u8], VbaError> {
        match self.modules.get(name) {
            Some(m) => Ok(&**m),
            None => Err(VbaError::ModuleNotFound(name.into())),
        }
    }
}

/// A vba reference
#[derive(Debug, Clone, Hash, Eq, PartialEq)]
pub struct Reference {
    /// name
    pub name: String,
    /// description
    pub description: String,
    /// location of the reference
    pub path: PathBuf,
}

impl Reference {
    /// Check if the reference location is accessible
    pub fn is_missing(&self) -> bool {
        !self.path.exists()
    }

    /// Gets the list of references from the `dir_stream` relevant part
    fn from_stream(stream: &mut &[u8], encoding: &XlsEncoding) -> Result<Vec<Reference>, VbaError> {
        debug!("read all references metadata");

        let mut references = Vec::new();
        let mut reference = Reference {
            name: "".to_string(),
            description: "".to_string(),
            path: "".into(),
        };

        loop {
            let check = stream.read_u16::<LittleEndian>();
            match check? {
                0x000F => {
                    // termination of references array
                    if !reference.name.is_empty() {
                        references.push(reference);
                    }
                    break;
                }
                0x0016 => {
                    // REFERENCENAME
                    if !reference.name.is_empty() {
                        references.push(reference);
                    }
                    let name = read_variable_record(stream, 1)?;
                    let name = encoding.decode_all(name);
                    reference = Reference {
                        name: name.clone(),
                        description: name,
                        path: "".into(),
                    };
                    check_variable_record(0x003E, stream)?; // unicode
                }
                0x0033 => {
                    // REFERENCEORIGINAL (followed by REFERENCECONTROL)
                    reference.set_libid(stream, encoding)?;
                }
                0x002F => {
                    // REFERENCECONTROL
                    *stream = &stream[4..]; // SizeTwiddled: len of total ref control
                    reference.set_libid(stream, encoding)?;

                    *stream = &stream[6..];
                    match stream.read_u16::<LittleEndian>()? {
                        0x0016 => {
                            // optional name record extended
                            read_variable_record(stream, 1)?; // name extended
                            check_variable_record(0x003E, stream)?; // name extended unicode
                            check_record(0x0030, stream)?;
                        }
                        0x0030 => (),
                        e => {
                            return Err(VbaError::Unknown {
                                typ: "token in reference control",
                                val: e,
                            });
                        }
                    }
                    *stream = &stream[4..];
                    reference.set_libid(stream, encoding)?;
                    *stream = &stream[26..];
                }
                0x000D => {
                    // REFERENCEREGISTERED
                    *stream = &stream[4..];
                    reference.set_libid(stream, encoding)?;
                    *stream = &stream[6..];
                }
                0x000E => {
                    // REFERENCEPROJECT
                    *stream = &stream[4..];
                    let absolute = read_variable_record(stream, 1)?; // project libid absolute
                    {
                        let absolute = encoding.decode_all(absolute);
                        reference.path = if let Some(stripped) = absolute.strip_prefix("*\\C") {
                            stripped.into()
                        } else {
                            absolute.into()
                        };
                    }
                    read_variable_record(stream, 1)?; // project libid relative
                    *stream = &stream[6..];
                }
                c => {
                    return Err(VbaError::Unknown {
                        typ: "check id",
                        val: c,
                    });
                }
            }
        }

        debug!("references: {references:#?}");
        Ok(references)
    }

    fn set_libid(&mut self, stream: &mut &[u8], encoding: &XlsEncoding) -> Result<(), VbaError> {
        let libid = read_variable_record(stream, 1)?; //libid twiddled
        if libid.is_empty() || libid.ends_with(b"##") {
            return Ok(());
        }
        let libid = encoding.decode_all(libid);
        let mut parts = libid.rsplit('#');
        match (parts.next(), parts.next()) {
            (Some(desc), Some(path)) => {
                self.description = desc.into();
                // use original path if already set
                if !path.is_empty() && self.path.as_os_str().is_empty() {
                    self.path = path.into();
                }
                Ok(())
            }
            _ => Err(VbaError::LibId),
        }
    }
}

/// A vba module
#[derive(Debug, Clone, Default)]
struct Module {
    /// module name as it appears in vba project
    name: String,
    stream_name: String,
    text_offset: usize,
}

fn read_dir_information(stream: &mut &[u8]) -> Result<XlsEncoding, VbaError> {
    debug!("read dir header");

    // PROJECTSYSKIND
    *stream = &stream[10..];

    // PROJECTCOMPATVERSION (optional)
    if read_u16(&stream[0..2]) == 0x004A {
        *stream = &stream[10..];
    }

    // PROJECTLCID and PROJECTLCIDINVOKE Records
    *stream = &stream[20..];

    // PROJECT Codepage
    let encoding = XlsEncoding::from_codepage(read_u16(&stream[6..8]))?;
    *stream = &stream[8..];

    // PROJECTNAME Record
    check_variable_record(0x0004, stream)?;

    // PROJECTDOCSTRING Record
    check_variable_record(0x0005, stream)?;
    check_variable_record(0x0040, stream)?; // unicode

    // PROJECTHELPFILEPATH Record - MS-OVBA 2.3.4.2.1.7
    check_variable_record(0x0006, stream)?;
    check_variable_record(0x003D, stream)?;

    // PROJECTHELPCONTEXT PROJECTLIBFLAGS and PROJECTVERSION Records
    *stream = &stream[32..];

    // PROJECTCONSTANTS Record
    check_variable_record(0x000C, stream)?;
    check_variable_record(0x003C, stream)?; // unicode

    Ok(encoding)
}

fn read_modules(stream: &mut &[u8], encoding: &XlsEncoding) -> Result<Vec<Module>, VbaError> {
    debug!("read all modules metadata");
    *stream = &stream[4..];

    let module_len = stream.read_u16::<LittleEndian>()? as usize;

    // PROJECTCOOKIE record: Id (2 bytes), Size (4 bytes), Cookie (2 bytes)
    *stream = &stream[8..];
    let mut modules = Vec::with_capacity(module_len);

    for _ in 0..module_len {
        let name = check_variable_record(0x0019, stream)?; // NameRecord
        let name = encoding.decode_all(name);

        check_variable_record(0x0047, stream)?; // NameUnicodeRecord

        let stream_name = check_variable_record(0x001A, stream)?;
        let stream_name = encoding.decode_all(stream_name);

        check_variable_record(0x0032, stream)?; // StreamNameUnicode
        check_variable_record(0x001C, stream)?; // StreamNameRecord
        check_variable_record(0x0048, stream)?; // DocStringUnicode

        check_record(0x0031, stream)?; // OffsetRecord (10 bytes)
        *stream = &stream[4..];
        let offset = stream.read_u32::<LittleEndian>()? as usize;

        check_record(0x001E, stream)?; // HelpContextRecord (10 bytes)
        *stream = &stream[8..];

        check_record(0x002C, stream)?; // CookieRecord (8 bytes)
        *stream = &stream[6..];

        // TypeRecord (6 bytes)
        match stream.read_u16::<LittleEndian>()? {
            0x0021 /* procedural module */ |
            0x0022 /* document, class or designer module */ => (),
            e => return Err(VbaError::Unknown { typ: "module typ", val: e }),
        }
        loop {
            *stream = &stream[4..]; // reserved (4 bytes)
            match stream.read_u16::<LittleEndian>() {
                Ok(0x0025 | 0x0028) => (), // ReadOnlyRecord | PrivateRecord (6 bytes each)
                Ok(0x002B) => break,       // Terminator (2 bytes)
                Ok(e) => {
                    return Err(VbaError::Unknown {
                        typ: "record id",
                        val: e,
                    })
                }
                Err(e) => return Err(VbaError::Io(e)),
            }
        }
        *stream = &stream[4..]; // reserved (4 bytes)

        modules.push(Module {
            name,
            stream_name,
            text_offset: offset,
        });
    }

    Ok(modules)
}

/// Reads a variable length record
///
/// `mult` is a multiplier of the length (e.g 2 when parsing `XLWideString`)
fn read_variable_record<'a>(r: &mut &'a [u8], mult: usize) -> Result<&'a [u8], VbaError> {
    let len = r.read_u32::<LittleEndian>()? as usize * mult;
    let (read, next) = r.split_at(len);
    *r = next;
    Ok(read)
}

/// Check that next record matches `id` and returns a variable length record
fn check_variable_record<'a>(id: u16, r: &mut &'a [u8]) -> Result<&'a [u8], VbaError> {
    if id == 0x0047 && (r.len() < 2 || read_u16(&r[..2]) != id) {
        Ok(&[]) // NameUnicodeRecord (0x0047) is optional
    } else {
        // id must match; consume and read variable-length payload
        check_record(id, r)?;
        let record = read_variable_record(r, 1)?;
        if log_enabled!(Level::Warn) && record.len() > 100_000 {
            warn!(
                "record id {} has a suspicious/huge length of {} (hex: {:x})",
                id,
                record.len(),
                record.len() as u32
            );
        }
        Ok(record)
    }
}

/// Check that next record matches `id`
fn check_record(id: u16, r: &mut &[u8]) -> Result<(), VbaError> {
    debug!("check record {id:x}");
    let record_id = r.read_u16::<LittleEndian>()?;
    if record_id == id {
        Ok(())
    } else {
        Err(VbaError::InvalidRecordId {
            expected: id,
            found: record_id,
        })
    }
}
