# Changelog

This is the changelog/release notes for the `calamine` crate.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).


## [Unreleased]

### Changed

- `DataType::as_i64` returns `None` for a float that is NaN, infinite or
  outside the `i64` range, instead of a saturated integer. In-range fractions
  are truncated toward zero, as before. [Issue #891] and [PR #892].

  [Issue #891]: https://github.com/tafia/calamine/issues/891
  [PR #892]: https://github.com/tafia/calamine/pull/892

## [0.41.0] - 2026-12-24

This release continues the hardening of `calamine` against malformed files,
and fixes several issues with reading formulas and number formats. It also
removes the merge cell functions that were deprecated in 0.36.0.

### Changed

- **Breaking:** Removed the deprecated merge cell functions
  `Xls::worksheet_merge_cells()`, `Xls::worksheet_merge_cells_at()`,
  `Xlsx::load_merged_regions()`, `Xlsx::merged_regions()`,
  `Xlsx::merged_regions_by_sheet()`, `Xlsx::worksheet_merge_cells()` and
  `Xlsx::worksheet_merge_cells_at()`. Use `merge_cells_by_sheet_name()` or
  `merge_cells_by_sheet_id()` instead. [PR #856].

  [PR #856]: https://github.com/tafia/calamine/pull/856

### Added

- Added `Range::into_rows()` to consume a `Range` and iterate over its rows
  as owned vectors, so that the rows can be returned from a function without
  cloning the cells. [Issue #173] and [PR #850].

  [Issue #173]: https://github.com/tafia/calamine/issues/173
  [PR #850]: https://github.com/tafia/calamine/pull/850

- Added API documentation and examples for datetimes, formulas, merged
  regions, pivot tables and VBA projects. [PR #861].

  [PR #861]: https://github.com/tafia/calamine/pull/861

### Fixed

- Fixed panics, stack overflows and large allocations when reading malformed
  XLS and XLSB files with truncated records, an invalid shared string table
  header or deeply nested formulas. These now return an error. [Issue #847],
  [PR #854], [PR #857] and [PR #867].

  [Issue #847]: https://github.com/tafia/calamine/issues/847
  [PR #854]: https://github.com/tafia/calamine/pull/854
  [PR #857]: https://github.com/tafia/calamine/pull/857
  [PR #867]: https://github.com/tafia/calamine/pull/867

- Fixed a panic when an XLSX pivot cache definition contains an XML error.
  This now returns an error. [PR #858].

  [PR #858]: https://github.com/tafia/calamine/pull/858

- Fixed XLSX, XLSM and XLSB files failing to open with a "header
  inconsistency detected" error when a zip local header has a different last
  modified time than the central directory. Excel reads these files.
  [Issue #844] and [PR #882].

  [Issue #844]: https://github.com/tafia/calamine/issues/844
  [PR #882]: https://github.com/tafia/calamine/pull/882

- Fixed XLSX cell values and formulas in a CDATA section being read as empty
  or truncated. [Issue #877] and [PR #878].

  [Issue #877]: https://github.com/tafia/calamine/issues/877
  [PR #878]: https://github.com/tafia/calamine/pull/878

- Fixed XLSB files failing to open when the elements in `workbook.bin.rels`
  have a namespace prefix, such as `ns0:Relationship`. [Issue #862] and
  [PR #865].

  [Issue #862]: https://github.com/tafia/calamine/issues/862
  [PR #865]: https://github.com/tafia/calamine/pull/865

- Fixed XLSB formulas that use `CHOOSE()` failing to read unless they had
  exactly three choices. [PR #859].

  [PR #859]: https://github.com/tafia/calamine/pull/859

- Fixed XLS formulas with a reference subexpression, such as the
  intersection `A1:C3 B1:B3` or the union in `SUM((A1,B2))`, being returned
  as "Unrecognised formula" by `worksheet_formula()`. [PR #872].

  [PR #872]: https://github.com/tafia/calamine/pull/872

- Fixed a double quote in a string literal in an XLS or XLSB formula not
  being doubled in the text returned by `worksheet_formula()`. A literal such
  as `a"b` is now returned as `"a""b"` instead of `"a"b"`. [PR #871].

  [PR #871]: https://github.com/tafia/calamine/pull/871

- Fixed number formats in BIFF5 and earlier XLS files losing their first
  character. A `GENERAL` format became `ENERAL` and was detected as a date
  format, so plain numbers were returned as dates. [Issue #870] and
  [PR #873].

  [Issue #870]: https://github.com/tafia/calamine/issues/870
  [PR #873]: https://github.com/tafia/calamine/pull/873

- Fixed cells with the built-in currency formats 5 to 8 having the format
  code "General" when the file doesn't define them, as files written by
  XlsxWriter and openpyxl do. [PR #874].

  [PR #874]: https://github.com/tafia/calamine/pull/874

- Fixed `as_duration()` returning `None` for an ODS duration of 24 hours or
  more. [PR #868].

  [PR #868]: https://github.com/tafia/calamine/pull/868

- Fixed the "Reader: More complex" and benchmark examples in the README,
  which used the old API and didn't compile. [PR #869].

  [PR #869]: https://github.com/tafia/calamine/pull/869


## [0.40.0] - 2026-12-07

This release continues the hardening of `calamine` against malformed files,
with fixes for panics and large allocations in the XLS, XLSB and ODS readers.

### Changed

- ODS error cells, such as `#DIV/0!` or `#N/A`, are now read as
  `Data::Error` values instead of strings. Error text that isn't recognized,
  such as an error name in another language, is read as
  `CellErrorType::Other`. [Issue #355] and [PR #835].

  [Issue #355]: https://github.com/tafia/calamine/issues/355
  [PR #835]: https://github.com/tafia/calamine/pull/835

- Updated `cfb` from 0.16 to 0.17. This fixes XLS files that failed to open
  with a malformed FAT or MiniFAT error. [Issue #837] and [PR #853].

  [Issue #837]: https://github.com/tafia/calamine/issues/837
  [PR #853]: https://github.com/tafia/calamine/pull/853

### Added

- Added `XlsOptions::max_cells` to limit the number of cells read from all
  the sheets of an XLS workbook. It defaults to `MAX_CELLS`. XLS files are
  read in full when they are opened, so previously a small file with cells
  far apart on several sheets could use a large amount of memory.
  [Issue #816] and [PR #849].

  [Issue #816]: https://github.com/tafia/calamine/issues/816
  [PR #849]: https://github.com/tafia/calamine/pull/849

- Added an example and README section that show how to stream the cells of
  an XLSX or XLSB worksheet with `worksheet_cells_reader()`. [PR #834].

  [PR #834]: https://github.com/tafia/calamine/pull/834

### Fixed

- Fixed panics when reading XLS and XLSB files with truncated formula tokens,
  or with sheet, function or name indexes outside their tables. These now
  return an error. [Issue #847], [PR #848] and [PR #852].

  [Issue #847]: https://github.com/tafia/calamine/issues/847
  [PR #848]: https://github.com/tafia/calamine/pull/848
  [PR #852]: https://github.com/tafia/calamine/pull/852

- Fixed an issue where a large space count in an ODS cell could use all
  available memory and abort the process. [Issue #847] and [PR #851].

  [PR #851]: https://github.com/tafia/calamine/pull/851

- Fixed XLS strings being read with a NUL after each character when the file
  declares a single byte code page, such as 1252, instead of UTF-16.
  [PR #843].

  [PR #843]: https://github.com/tafia/calamine/pull/843

- Fixed XLS and XLSB strings losing a leading byte order mark character.
  [PR #838].

  [PR #838]: https://github.com/tafia/calamine/pull/838

- Fixed XLSX shared string indexes and numbers that are padded with spaces
  failing to parse. [PR #845].

  [PR #845]: https://github.com/tafia/calamine/pull/845

- Fixed XLSB cells stored as short cell records being read as empty.
  [Issue #832] and [PR #833].

  [Issue #832]: https://github.com/tafia/calamine/issues/832
  [PR #833]: https://github.com/tafia/calamine/pull/833

- Fixed XLSB formula references to a sheet in another workbook being read as
  a sheet of the current workbook. [PR #783].

  [PR #783]: https://github.com/tafia/calamine/pull/783

- Fixed custom number formats being read as numbers instead of dates when
  their only date token is the day of the week (`aaa`, `aaaa`), the Buddhist
  era year (`bb`, `bbbb`), the era year (`e`) or the era name (`g`).
  [PR #831], [PR #836] and [PR #840].

  [PR #831]: https://github.com/tafia/calamine/pull/831
  [PR #836]: https://github.com/tafia/calamine/pull/836
  [PR #840]: https://github.com/tafia/calamine/pull/840


## [0.39.0] - 2026-11-29

This release contains a large number of fixes for panics, hangs and large
allocations when reading malformed files. It also contains some breaking
changes, listed below. This is the first in a series of releases that aim to
harden `calamine`.

These fixes and changes may result in regressions where `calamine` now rejects a
file that it parsed previously, even if it was unintentional. If you encounter a
case like that, please open a bug report and we will review it.

### Changed

- **Breaking:** `Range::from_sparse()` now returns a `Result` with a
  `CellLimitExceeded` error when the range would hold more than `MAX_CELLS`
  (100 million) cells. Previously a worksheet with cells far apart, such as
  `A1` and `XFD1048576`, could abort the process while allocating the range.
  [Issue #693] and [PR #697].

  [Issue #693]: https://github.com/tafia/calamine/issues/693
  [PR #697]: https://github.com/tafia/calamine/pull/697

- **Breaking:** The public error enums `Error`, `XlsxError`, `XlsbError`,
  `XlsError`, `OdsError`, `DeError` and `VbaError` are now `#[non_exhaustive]`
  so that new error variants can be added without a breaking change. The
  unused `XlsError::InvalidFormat`, `OdsError::AttrError` and
  `OdsError::EncodingError` variants were removed.

- **Breaking:** `CellErrorType` is now `#[non_exhaustive]` and has variants
  for the newer Excel error values such as `#SPILL!` and `#CALC!`. In XLSX
  files, error values that aren't recognized are returned as
  `CellErrorType::Other` instead of failing the whole sheet. [Issue #754] and
  [PR #793].

  [Issue #754]: https://github.com/tafia/calamine/issues/754
  [PR #793]: https://github.com/tafia/calamine/pull/793

- **Breaking:** Replaced the built-in Compound File Binary (CFB) handling with
  the `cfb` crate. This changes the `VbaProject::new()` method and drops the
  `VbaProject::from_cfb()` method. It also raises the MSRV from 1.88 to 1.89.
  [PR #551].

  [PR #551]: https://github.com/tafia/calamine/pull/551

- Updated `zip` from 9.0 to 9.1 in order to take advantage of additional
  protective features. Zip entry names are now matched as bytes, so a zip entry
  whose name isn't valid UTF-8 no longer causes an error when a file is opened.
  [PR #772] and [PR #826].

  [PR #772]: https://github.com/tafia/calamine/pull/772
  [PR #826]: https://github.com/tafia/calamine/pull/826

- Improved XLS performance slightly by decoding compressed UTF-16LE strings
  without a temporary buffer. [PR #809].

  [PR #809]: https://github.com/tafia/calamine/pull/809

### Added

- Added support for reading shared and array formulas in XLSX, XLSB and XLS
  files. Previously only the first cell of a filled-down formula range in XLS
  and XLSB files returned a formula. [Issue #443], [PR #712], [PR #808] and
  [PR #788].

  [Issue #443]: https://github.com/tafia/calamine/issues/443
  [PR #712]: https://github.com/tafia/calamine/pull/712
  [PR #808]: https://github.com/tafia/calamine/pull/808
  [PR #788]: https://github.com/tafia/calamine/pull/788

- Added `Xlsb::merge_cells_by_sheet_name()` and
  `Xlsb::merge_cells_by_sheet_id()` to read merged cells from XLSB files,
  matching the existing XLSX and XLS methods. [PR #768].

  [PR #768]: https://github.com/tafia/calamine/pull/768

### Fixed

- Fixed XLS and XLSB formulas being returned with the wrong columns, `$`
  markers or sheets in cell references. [PR #776] and [PR #779].

  [PR #776]: https://github.com/tafia/calamine/pull/776
  [PR #779]: https://github.com/tafia/calamine/pull/779

- Fixed XLS and XLSB formulas being returned without quotes around sheet
  names, so that a reference to `'My Sheet'!A1` was returned as
  `My Sheet!A1`. [PR #780].

  [PR #780]: https://github.com/tafia/calamine/pull/780

- Fixed `>=` and `>` being swapped in formulas returned from XLS and XLSB
  files. [PR #788].

- Fixed XLSB formulas that use the intersection or union reference operators,
  such as `=SUM(A1:B2 B1:C3)`, failing with a `Ptg` error. [PR #777].

  [PR #777]: https://github.com/tafia/calamine/pull/777

- Fixed XLSB formula cells whose cached value is an error, such as a
  `VLOOKUP()` that returns `#N/A`, being read as empty cells. [PR #775].

  [PR #775]: https://github.com/tafia/calamine/pull/775

- Fixed XLSX and XLSB workbooks that contain an Excel 4.0 macro sheet failing
  to open. [Issue #802] and [PR #803].

  [Issue #802]: https://github.com/tafia/calamine/issues/802
  [PR #803]: https://github.com/tafia/calamine/pull/803

- Fixed XLS defined names with array constants being read from the wrong
  bytes, which could also panic for BIFF5 files. [Issue #814] and [PR #815].

  [Issue #814]: https://github.com/tafia/calamine/issues/814
  [PR #815]: https://github.com/tafia/calamine/pull/815

- Fixed XLS number formats being ignored when the `Format` record had an
  unexpected id. [Issue #798] and [PR #804].

  [Issue #798]: https://github.com/tafia/calamine/issues/798
  [PR #804]: https://github.com/tafia/calamine/pull/804

- Fixed number formats where an `_`, `\` or `*` inside quoted text inverted the
  quoting of the rest of the format. [PR #828].

  [PR #828]: https://github.com/tafia/calamine/pull/828

- Fixed ODS reading of rows with whitespace-only text between cell elements.
  [Issue #743] and [PR #744].

  [Issue #743]: https://github.com/tafia/calamine/issues/743
  [PR #744]: https://github.com/tafia/calamine/pull/744

- Fixed XLSX reading of reversed dimension references such as `C5:A1`, which
  caused an underflow. [Issue #692] and [PR #695].

  [Issue #692]: https://github.com/tafia/calamine/issues/692
  [PR #695]: https://github.com/tafia/calamine/pull/695

- Fixed XLSX table data being shortened by the header row count instead of the
  totals row count. [PR #829].

  [PR #829]: https://github.com/tafia/calamine/pull/829

- Fixed the following issues with malformed or crafted files, which now return
  an error or are read correctly instead of causing a panic, a hang or a large
  allocation:

  - XLSX cell references beyond the grid limits, such as `XFE1` or
    `A1048577`. [Issue #694] and [PR #696].
  - XLSX shared string tables with a very large `uniqueCount`. [Issue #684]
    and [PR #797].
  - XLSX shared formulas with a very large index, tables with very large
    ranges or row counts, and tables or pivot tables for sheets at the root of
    the file. [PR #829].
  - XLSB records with out-of-range indexes or short lengths. [Issue #799] and
    [PR #800].
  - XLS sheet offsets past the end of the workbook stream and short workbook
    records. [Issue #818], [PR #822] and [PR #823].
  - XLS `DIMENSIONS` records with a very large range. [Issue #806] and
    [PR #807].
  - XLS files and VBA projects with malformed compound file structures.
    [Issue #764] and [PR #551].
  - ODS files with unclosed `table:table` or `office:annotation` elements,
    which looped forever. [Issue #773] and [PR #774].
  - Zip files whose local headers don't match the central directory, so that
    calamine and other tools could read different data from the same file.
    [Issue #748] and [PR #826].

  [Issue #694]: https://github.com/tafia/calamine/issues/694
  [PR #696]: https://github.com/tafia/calamine/pull/696
  [Issue #684]: https://github.com/tafia/calamine/issues/684
  [PR #797]: https://github.com/tafia/calamine/pull/797
  [Issue #799]: https://github.com/tafia/calamine/issues/799
  [PR #800]: https://github.com/tafia/calamine/pull/800
  [Issue #818]: https://github.com/tafia/calamine/issues/818
  [PR #822]: https://github.com/tafia/calamine/pull/822
  [PR #823]: https://github.com/tafia/calamine/pull/823
  [Issue #806]: https://github.com/tafia/calamine/issues/806
  [PR #807]: https://github.com/tafia/calamine/pull/807
  [Issue #764]: https://github.com/tafia/calamine/issues/764
  [Issue #773]: https://github.com/tafia/calamine/issues/773
  [PR #774]: https://github.com/tafia/calamine/pull/774
  [Issue #748]: https://github.com/tafia/calamine/issues/748


## [0.38.0] - 2026-11-02

### Added

- **Added an XLSX API to read cell styles.** A long requested feature.

  The new `worksheet_style()` method returns a `StyleRange` of `Style` values
  holding the font, fill, borders, alignment, number format and protection of
  each cell, with theme and indexed colors resolved, including tints.

  For streaming, `XlsxCellReader` adds the `next_cell_with_style_id()` method,
  which returns each cell value together with its style id in a single pass, and
  `styles()` to resolve the id to a `Style`. Formats without style support
  return an empty `StyleRange`. See also the `xlsx_style_stream.rs` example. [PR
  #653] and [PR #682].

  [PR #653]: https://github.com/tafia/calamine/pull/653
  [PR #682]: https://github.com/tafia/calamine/pull/682

- Added `workbook_properties()` methods to `Xls` and `Ods` in addition to the
  `xlsx` and `xlsb` support in the previous release. The workbook document
  properties can now be read from all the supported formats, including via
  `open_workbook_auto()`. [PR #756] and [PR #757].

  [PR #756]: https://github.com/tafia/calamine/pull/756
  [PR #757]: https://github.com/tafia/calamine/pull/757

- Added `WorkbookProperties::custom_properties` to read the custom, user
  defined, document properties as a map of property name to text value.
  [PR #750].

  [PR #750]: https://github.com/tafia/calamine/pull/750

### Fixed

- Fixed XLSX reading of packages whose main workbook part isn't named
  `xl/workbook.xml`. The part name is now read from `_rels/.rels`. [Issue #752]
  and [PR #753].

  [Issue #752]: https://github.com/tafia/calamine/issues/752
  [PR #753]: https://github.com/tafia/calamine/pull/753

- Fixed XLSX decoding of `_xHHHH_` string escapes to handle all UTF-16 code
  units, including surrogate pairs, instead of only `_x00HH_`. [PR #751] and
  [PR #767].

  [PR #751]: https://github.com/tafia/calamine/pull/751
  [PR #767]: https://github.com/tafia/calamine/pull/767

- Fixed XLSB date and time formats not being applied to whole-number cell
  values stored as integer RK records. These were returned as `Data::Int`
  instead of `Data::DateTime`. [PR #758].

  [PR #758]: https://github.com/tafia/calamine/pull/758

- Fixed an XLSB panic on malformed `BrtName` records, which now return an
  error. [Issue #760] and [PR #761].

  [Issue #760]: https://github.com/tafia/calamine/issues/760
  [PR #761]: https://github.com/tafia/calamine/pull/761

- Fixed a panic and an unbounded allocation in the CFB reader on malformed
  compound files, which affected XLS files and VBA projects. [PR #762].

  [PR #762]: https://github.com/tafia/calamine/pull/762

- Fixed the XLS reader to ignore the case of the `Workbook` and `Book` stream
  names, so that files with a `WORKBOOK` stream open as they do in LibreOffice.
  [Issue #618] and [PR #755].

  [Issue #618]: https://github.com/tafia/calamine/issues/618
  [PR #755]: https://github.com/tafia/calamine/pull/755

- Fixed XLS decoding of BIFF5 strings in multibyte code pages such as
  Shift-JIS, GBK and Big5, which previously acquired NUL and replacement
  characters. [PR #765].

  [PR #765]: https://github.com/tafia/calamine/pull/765

- Fixed an XLS panic on BIFF5 formulas with a `PtgStr` string literal, which
  has no flags byte before BIFF8. [PR #703].

  [PR #703]: https://github.com/tafia/calamine/pull/703

- Fixed ODS error cells, such as `#DIV/0!`, to return their displayed text
  instead of an empty string. [Issue #720] and [PR #739].

  [Issue #720]: https://github.com/tafia/calamine/issues/720
  [PR #739]: https://github.com/tafia/calamine/pull/739

- Fixed ODS cell text to include tabs (`text:tab`) and soft line breaks
  (`text:line-break`), which were previously dropped. [PR #759].

  [PR #759]: https://github.com/tafia/calamine/pull/759

- Fixed `ExcelDateTime::to_ymd_hms_milli()` for times that round up to
  midnight, which were returned as hour 24 of the same day instead of rolling
  over to the next day. [PR #763].

  [PR #763]: https://github.com/tafia/calamine/pull/763


## [0.37.0] - 2026-10-18

### Changed

- Updated dependencies for release 0.37.0:

  - `zip`: 8.6 to 9.0, since the 8.x releases were yanked upstream. `ZipError`
    is part of the public error types, hence the minor version bump. [PR #741].
  - `quick-xml`: 0.41 to 0.42. [PR #711].

  [PR #741]: https://github.com/tafia/calamine/pull/741
  [PR #711]: https://github.com/tafia/calamine/pull/711

### Added

- Added `workbook_properties()` methods to `Xlsx`, `Xlsb` and `Sheets` to read
  the workbook document properties, such as creator, title, and creation date,
  into a new `WorkbookProperties` struct. [Issue #677] and [PR #685].

  [Issue #677]: https://github.com/tafia/calamine/issues/677
  [PR #685]: https://github.com/tafia/calamine/pull/685

### Fixed

- Fixed an issue with XLS worksheets that contain nested substreams, such as an
  embedded chart, leaking the chart cells into the worksheet. [PR #701].

  [PR #701]: https://github.com/tafia/calamine/pull/701

- Fixed an issue where the column letters beyond `Z` in formulas where
  reconstructed incorrectly. [PR #699].

  [PR #699]: https://github.com/tafia/calamine/pull/699

  [PR #707]: https://github.com/tafia/calamine/pull/707

- Fixed the XLSX 1904 date epoch flag being reset by an `<x15:workbookPr>`
  extension element. [Issue #706].

  [Issue #706]: https://github.com/tafia/calamine/issues/706

- Fixed an issue to allow XLSX formula string results to decode Excel `_xHHHH_`
  escapes, in the same way as shared and inline strings. [PR #727].

  [PR #727]: https://github.com/tafia/calamine/pull/727

- Fixed an issue to allow XLSX hyperlink attributes to decode XML entities, so
  that `&` in a URL is no longer returned as `&amp;`. [PR #728].

  [PR #728]: https://github.com/tafia/calamine/pull/728

- Fixed an XLS panic on a `PtgExp` formula token with a truncated operand.
  [PR #707].

- Fixed XLS parsing of `PtgStr` formula tokens with UTF-16 string operands.
  [PR #730].

  [PR #730]: https://github.com/tafia/calamine/pull/730

- Fixed XLS parsing to accept `DIMENSIONS` records with 2 extra trailing bytes.
  [PR #735].

  [PR #735]: https://github.com/tafia/calamine/pull/735

- Fixed the CFB reader to check the header sector counts before allocating, to
  avoid huge allocations on corrupt files. [PR #729].

  [PR #729]: https://github.com/tafia/calamine/pull/729

- Fixed the East Asian built-in number formats (ids 27-36 and 50-58) to be
  recognized as dates and times instead of numbers. [PR #734].

  [PR #734]: https://github.com/tafia/calamine/pull/734

- Fixed a panic in `ExcelDateTime::to_ymd_hms_milli()` for very large serial
  dates. Values are now limited to 9999-12-31. [Issue #722].

  [Issue #722]: https://github.com/tafia/calamine/issues/722

- Fixed XLSX boolean cells to only accept `0`, `1`, `false` and `true`. Any
  other value is now an error instead of being read as `true`. [Issue #724].

  [Issue #724]: https://github.com/tafia/calamine/issues/724


## [0.36.1] - 2026-07-27

### Fixed

- Fixed a regression in 0.36.0 that broke Strict OOXML (ISO/IEC 29500)
  `_rels/.rels` links.

  [PR #681]: https://github.com/tafia/calamine/pull/681

- Fixed XLS string handling to preserve empty strings instead of discarding
  them. [PR #679].

  [PR #679]: https://github.com/tafia/calamine/pull/679

- Fixed XLSB workbook parsing to consume the body of unhandled workbook-global
  records. A leftover body was misread as the next record id, which either
  silently dropped the worksheet or panicked from an empty buffer. [PR #675].

  [PR #675]: https://github.com/tafia/calamine/pull/675


## [0.36.0] - 2026-07-06

### Added

- Added an XLSX streaming API for cell and formula records, including shared
  formula metadata. There are two new APIs:
  `XlsxCellReader::next_cell_with_formula()` and
  `XlsxCellReader::next_cell_with_formula_metadata()`. Previously it required 2
  separate reads to get similar information. [PR #654].

  [PR #654]: https://github.com/tafia/calamine/pull/654

- Added a per-sheet, lazy XLSX API to read worksheet hyperlinks:
  `Xlsx::hyperlinks_by_sheet_name()` and `Xlsx::hyperlinks_by_sheet_id()`. Each
  hyperlink reports its anchor range (`Dimensions`), external target
  (URL/file/mailto), optional internal location, displayed text, and optional
  tooltip. [PR #659].

  [PR #659]: https://github.com/tafia/calamine/pull/659

- Extended the `picture` feature to also extract cell position information and
  the raw image data, and to handle newer Excel 365 style embedded images.
  [PR #652].

  [PR #652]: https://github.com/tafia/calamine/pull/652

- Added support for reading XLSX rich string (`rstring`) records. [Issue #655].

  [Issue #655]: https://github.com/tafia/calamine/issues/655

### Changed

- Updated dependencies and the minimum supported Rust version (MSRV) for
  release 0.36.0:

  - `atoi_simd`: 0.17 → 0.18. [PR #672]
  - `zip`: 7.0 → 8.6. This raises the MSRV from 1.83 to 1.88. [PR #672]
  - `quick-xml`: 0.39 → 0.41, to address advisories [RUSTSEC-2026-0194] and
    [RUSTSEC-2026-0195]. [Issue #674].

  [PR #672]: https://github.com/tafia/calamine/pull/672
  [Issue #674]: https://github.com/tafia/calamine/issues/674
  [RUSTSEC-2026-0194]: https://rustsec.org/advisories/RUSTSEC-2026-0194.html
  [RUSTSEC-2026-0195]: https://rustsec.org/advisories/RUSTSEC-2026-0195.html

- Performance improvements:
  - Custom zero-overhead attribute extraction and optimized `local_name`
    matching. [PR #621]
  - Optimized buffer use for XLSB cell reads. [PR #662]

  [PR #621]: https://github.com/tafia/calamine/pull/621
  [PR #662]: https://github.com/tafia/calamine/pull/662

- Refactored and unified the merged-cell handling APIs. For historical reasons
  the XLSX methods for accessing merged cells were duplicated. This change
  introduces a cleaner API, deprecates the older methods, and aligns the XLS
  merged-cell handling with the new XLSX APIs. [Issue #536].

  [Issue #536]: https://github.com/tafia/calamine/issues/536

- Made XLSX package path resolution more robust for non-standard package
  layouts. [Issue #638].

  [Issue #638]: https://github.com/tafia/calamine/issues/638

- Changed XLSX `<t>` text handling in shared strings and inline strings to trim
  leading and trailing ASCII whitespace (space, tab, CR, LF) unless the element
  carries `xml:space="preserve"`.  See [PR #671] and [PR #673].

  [PR #671]: https://github.com/tafia/calamine/pull/671
  [PR #673]: https://github.com/tafia/calamine/pull/673


### Fixed

- Fixed XLSX shared-formula cell-name replacement to be more precise for defined
  names. [PR #664].

  [PR #664]: https://github.com/tafia/calamine/pull/664

- Fixed XLSX custom number-format detection to treat the `*` (fill/repeat)
  operator as escaping the character that follows it. [PR #667].

  [PR #667]: https://github.com/tafia/calamine/pull/667

- Improved the XLS error message when a file is too small to be a valid
  workbook. [PR #670].

  [PR #670]: https://github.com/tafia/calamine/pull/670


## [0.35.0] - 2026-5-10

### Added

- Added `has_1904_epoch()` method to Xls/Xlsx/Xlsb structs to allow the user to
  determine which date epoch is in use by Excel. [PR #630].

  [PR #630]: https://github.com/tafia/calamine/pull/630

- Made `RowDeserializer` public to allow a custom `DeserializeSeed`.
  [PR #635].

  [PR #635]: https://github.com/tafia/calamine/pull/635

### Changed

- Added deserialization examples. [PR #649].

  [PR #649]: https://github.com/tafia/calamine/pull/649

- Performance improvements:
  - Optimized `<v>` cell value parsing. [PR #622]
  - Optimized cell reference parsing. [PR #623]

  [PR #622]: https://github.com/tafia/calamine/pull/622
  [PR #623]: https://github.com/tafia/calamine/pull/623

### Fixed

- Fixed issue with redundant `<v>` value in inlineStr XLSX cells. [Issue #633].

  [Issue #633]: https://github.com/tafia/calamine/issues/633

- Fixed issue when processing XLSX files to ignore namespace prefix when reading
  relation ids. Previously accepted only `r:` and `relationships:` prefixes.
  [Issue #634].

  [Issue #634]: https://github.com/tafia/calamine/issues/634

- Fixed XLSX issue where rich text `<r>` elements were ignored after initial
  plain `<t>` elements. [Issue #636].

  [Issue #636]: https://github.com/tafia/calamine/issues/636

- Fixed XLS issue where date format was ignored for formula values.
  [Issue #640].

  [Issue #640]: https://github.com/tafia/calamine/issues/640

- Fixed XLSX shared formula expansion corrupting function names. The
  `replace_cell_names()` function treated `LOG10` as a cell reference (column
  LOG, row 10). [Issue #644].

  [Issue #644]: https://github.com/tafia/calamine/issues/644

- Fixed XLSX `inlineStr` issue for elements that contain CDATA. [Issue #648].

  [Issue #648]: https://github.com/tafia/calamine/issues/648

- Fixed panic when parsing formulas in XLS BIFF5 workbooks.The `parse_formula`
  function decoded the non-3D PtgRef, PtgArea, PtgRefErr, and PtgAreaErr tokens
  assuming BIFF8 sizes. [PR #643].

  [PR #643]: https://github.com/tafia/calamine/pull/643

- Fixed XLS panic with unsupported formula functions. Handle unsupported XLS
  function ids as formula parse errors instead of indexing past the function
  table. [Issue #646].

  [Issue #646]: https://github.com/tafia/calamine/issues/646


## [0.34.0] - 2026-03-07

### Changed

- Updated benchmarking to uses the `criterion.rs` crate. This removed the
  requirement for using `+nightly` for `cargo bench`. [PR #620].

  [PR #620]: https://github.com/tafia/calamine/pull/620

- Updated dependencies for release 0.34.0:

  - `quick-xml`: 0.38 -> 0.39. [PR #617]

  [PR #617]: https://github.com/tafia/calamine/pull/617

- Refactored CFB to resolve special case in the caller of `fn get_chain`.
  [PR #615].

  [PR #615]: https://github.com/tafia/calamine/pull/615

- Performance improvements:
  - Cell reader buffer reuse and optimized maps. [PR #611]
  - Optimized XLS sector chain reads. [PR #609]
  - Ensured `fast_float2` is used at all float-parsing call sites. [PR #608]
  - Cached path and attr lookups, reused buffers, minimized allocations. [PR #606]

  [PR #606]: https://github.com/tafia/calamine/pull/606
  [PR #608]: https://github.com/tafia/calamine/pull/608
  [PR #609]: https://github.com/tafia/calamine/pull/609
  [PR #611]: https://github.com/tafia/calamine/pull/611

### Fixed

- Fixed capitalized workbook/book stream handling in XLS files. [PR #618].

  [PR #618]: https://github.com/tafia/calamine/pull/618

- Fixed issue where BIFF5 `Lbl` and `ExternSheet` records were incorrectly
  parsed as BIFF8. [PR #613].

  [PR #613]: https://github.com/tafia/calamine/pull/613

- Fixed VBA `check_variable_record` to handle optional records. [PR #614].

  [PR #614]: https://github.com/tafia/calamine/pull/614

- Fixed premature error when BIFF version is not Biff8 in XLS files. [PR #619].

  [PR #619]: https://github.com/tafia/calamine/pull/619

- Fixed issue where XLSX cells with an empty `<v/>` value returned a string with
  index 0 instead of an Empty value. [Issue #607].

  [Issue #607]: https://github.com/tafia/calamine/issues/607

- Fixed millisecond rounding issue where 1000 milliseconds weren't rounded up to
  the next second. [Issue #602], [PR #605].

  [Issue #602]: https://github.com/tafia/calamine/issues/602
  [PR #605]: https://github.com/tafia/calamine/pull/605


## [0.33.0] - 2026-02-04

### Added

- Added support for reading data from Pivot Tables, which involves reading data
  from the internal Pivot Cache. [PR #559].

  [PR #559]: https://github.com/tafia/calamine/pull/559

### Changed

- Update dependencies for release 0.33.0:

  - `zip`: 4.2.0 -> 7.0.
  - `atoi_simd`: 0.16 -> 0.17

### Fixed

- Fixed potential memory exhaustion issue in ODS files that could be triggered
  via repeated empty rows/columns.

  The fix adds limits to prevent memory exhaustion from malicious ODS files that
  declare billions of repeated cells via `table:number-rows-repeated` and
  `table:number-columns`-repeated attributes.

  The change adds the following protection layers:

  - Add cap for columns per row at `MAX_COLUMNS` (16,384).
  - Add cap for total row repeats at `MAX_ROWS` (1,048,576).
  - Add cap for total cells at `MAX_CELLS` (100 million) in `get_range()`.

  These limits match XLSX's existing row/column limits and prevent a 7KB
  malicious file from attempting to allocate memory for 17+ billion cells.

  When MAX_CELLS is exceeded, return `OdsError::CellLimitExceeded` instead
  of silently returning an empty range. This ensures callers are properly
  informed of truncation rather than receiving silent data loss.

  [Issue #594], [PR #596].

  [Issue #594]: https://github.com/tafia/calamine/issues/594
  [PR #596]: https://github.com/tafia/calamine/pull/596

- Fixed an issue where XLSX files with tables that had the internal `insertRow`
  attribute set returned a `Dimensions` object where the end row was less than
  the start row. This caused an assert/panic when trying to create a `Range`
  object to return the table range. [Issue #589].

  [Issue #589]: https://github.com/tafia/calamine/issues/589

- Fixed an issue with XLSX files where worksheet tables used the unusual, but
  valid, absolute reference system like `"/xl/tables/table1.xml"` instead of the
  common Excel generated relative system `"../tables/table1.xml"`. [Issue #587].

  [Issue #587]: https://github.com/tafia/calamine/issues/587


## [0.32.0] - 2025-11-20

### Changed

- Refactored VBA reading functions to be on-demand for better performance.

- Simplified `vba_project()` function return type from `Option<Result<T>>` to
  `Result<Option<T>>` for more idiomatic error handling. This is a breaking
  change.

### Fixed

- Fixed out-of-memory vulnerabilities in XLS file parsing by bounding
  allocations.

- Fixed and extended support for XLSX shared formulas with handling of ranges,
  absolute references, and column/row ranges in XLSX files.

- Fixed XLSX issue with missing shared string sub-elements. Also improved error
  messages for shared string parsing issues.

- Fixed acceptance of XLS `XLUnicodeRichExtendedString` records without reserved
  tags.

- Fixed various edge cases in XLS handling that could lead to parsing errors.


## [0.31.0] - 2025-09-27

### Changed

- Upgraded `quick-xml` to v0.38. This was a significant change in `quick-xml`
  relative to v0.37 and required changes in `calamine` to entity handling. It
  also fixes EOL handling which may lead to regressions in `calamine`
  applications if they expected to see `"\r\n"` in strings instead of the
  correct (for XML and Excel) `"\n"`.

  For most users these will be inconsequential changes but please take note
  before upgrading production code.

- Renamed the `"dates"` feature flag to `"chrono"` since there is now some
  native date handling features without `"chrono"`. The `"chrono"` flag is more
  specific and accurate. The `"dates"` flag is still supported as before for
  backward compatibility.

  This change also made some datatype methods related to date/times available in
  the `"default"` feature set. They were previously hidden unnecessarily behind
  the "dates/"chrono" flag.

### Added

- Added a conversion function to `ExcelDateTime` to convert the inner serial
  Excel datetime to standard year, month, date, hour, minute, second and
  millisecond components. Works for 1900 and 1904 epochs.

### Fixed

- Fixed issue where Excel xlsx shared formula failed if it contained Unicode
  characters. [Issue #553].

  [Issue #553]: https://github.com/tafia/calamine/issues/553

- Fixed issue where Excel XML escapes in strings weren't unescaped. For example
  `"_x000D_" -> "\r"`. [Issue #469].

  [Issue #469]: https://github.com/tafia/calamine/issues/469


## [0.30.1] - 2025-09-06

### Added

- Added `Debug` and `Clone` to `Table` for easier debugging. [PR #547].

  [PR #547]: https://github.com/tafia/calamine/issues/547

### Fixed

- Fixed issue [Issue #548] for xls files where the `SST` record had an incorrect
  number of unique strings.

  [Issue #548]: https://github.com/tafia/calamine/issues/548


## [0.30.0] - 2025-08-07

### Changed

- Unpinned the `zip.rs` dependency from v4.2.0 to allow cargo to choose the
  correct version for the user's rustc version.

  The Rust MSRV was bumped to v1.75.0 (which it should have been for for
  `zip.rs` compatibility in previous releases).

  See the discussion at [Issue #527].

  [Issue #527]: https://github.com/tafia/calamine/issues/527


## [0.29.0] - 2025-07-17

### Added

- Add additional documentation and examples for the `Range`, `Cell`, `XlsxError`
  and `Table` structs, and `Xlsx` Table and Merge methods. Issue #459

### Changed

- Pin zip.rs to v4.2.0.

  The current latest release of `zip.rs`, v4.3.0, requires a MSRV of v1.85.0.
  This release pins `zip.rs` to v4.2.0 to allow users to maintain a MSRV of
  v1.73.0 for at least one more release. It is likely that `calamine` v0.30.0 or
  later will move back to the latest `zip.rs` v4.x and require rustc v1.85.0.

### Fixed

- Fixed issue where XLSX files had Windows style directory separators for
  internal paths instead of the required Unix style separators. Issue #530.
- Fixed several XLS parsing issues which could lead to out-of-memory errors. PR
  #525.
- Fixed numeric underflow in `Xlsx::from_sparse()` and also ensured that the
  associated `Range` of cells would be in row-column order. PR #524.

## [0.28.0] - 2025-06-19

### Changed

- Bump zip to 4.0.

## [0.27.0] - 2025-04-22

### Added

- (xls): add one more `Error` variant related to formatting.

### Changed

- Bump dependencies.
- (xls): Invalid formats parsing.
- Always parse string cell as string.
- Pin zip crate to 2.5.
- (xlsx): check 'closing' tag name with more prefixes.

## [0.26.1] - 2024-10-10

### Fixed

- Sparse cells expect 0 index rows, even when using `header_row`.

## [0.26.0] - 2024-10-08

### Added

- Ability to merge cells from xls and xlsx.
- Options to keep first empty rows for xlsx.
- Support consecutive repeated empty cells for ods.
- New `header_row` config.

### Changed

- Bump MSRV to 1.73.
- Fix broken links in README.
- Enable dates and pictures features in `docs.rs` build.
- Fix broken fuzzer.

## [0.25.0] - 2024-05-25

### Added

- Add `is_error` and `get_error` methods to the `DataType` trait.
- Add deserializer helper functions.
- Support getting merged region.
- `Range::headers` method.
- Expose some `Dimensions` methods.

### Changed

- Use `OnceLock` instead of `once_cell` crate (MSRV: 1.71).

### Fixed

- Use case insensitive comparison when searching for file in xlsx.
- Do not panic when reading cell format with invalid index.

## [0.24.0] - 2024-02-08

### Added

- Introduce a `DataType` trait implemented by both `Data` and `DataRef`.
- `Data` and `DataType` now return `Some(0{.0})` and `Some(1{.0})` rather than
  `None` when `.as_i64` or `.as_f64` is used on a Bool value.
- Detect xlsb/ods password protected files.
- Introduce `is_x` methods for date and time variants.

### Changed

- **BREAKING**: rename `DataType` enum to `Data` and `DataTypeRef` to `DataRef`.
- DateTime(f64) to DateTime(ExcelDateTime).

### Fixed

- Getting tables names from xlsx workbooks without `_rels` files.

## [0.23.1] - 2023-12-19

### Fixed

- `worksheet_formula` not returning all formula.

## [0.23.0] - 2023-12-12

### Added

- New `DataTypeRef` available from `worksheet_range_ref` to reduce memory usage.
- Detect if workbook is password protected.

### Changed

- Add benchmark plot.

### Fixed

- Truncated text in xls.

## [0.22.1] - 2023-10-08

### Added

- Support label cells for xls.

### Changed

- Update GitHub actions.
- Clippy.
- Preallocate several buffers.

### Fixed

- Regression on `Range::get`.
- Spelling of formula error type.

## [0.22.0] - 2023-09-04

### Added

- Add support of sheet type and visibility.
- Implement blank string handling.

### Changed

- Improve `de_opt_f64` example.
- Remove datetime notice from README.
- Clippy.
- Bump MSRV to 1.63 (breaking).
- Set edition to 2021.

## [0.21.2] - 2023-06-25

### Fixed

- Formula with string not displaying properly.

## [0.21.1] - 2023-06-17

### Changed

- Bump MSRV to 1.60.0 due to log dependencies.

### Fixed

- Xls: formula values ignored.
- Xls: formula (string) not displayed properly.

## [0.21.0] - 2023-06-13

### Added

- Support for duration.

### Changed

- Add MSRV.

### Fixed

- (xlsx) support `r` attribute.
- Support `PROJECTCOMPATVERSION` in vba.
- Incorrect date parsing due to excel bug.

## [0.20.0] - 2023-05-29

### Added

- (all) parse format/style information to infer cell as datetime.
- (ods) support number-columns-repeated attribute.

### Changed

- Bump dependencies.
- Multiple clippy refactorings.

## [0.19.2] - 2023-02-09

### Added

- Extract picture data by turning `picture` feature on.

## [0.19.1] - 2022-10-20

### Fixed

- Wrong range len calculation.
- Date precision.

## [0.19.0] - 2022-10-20

### Added

- Always return sheet names in lexicographic order (`BTreeMap`).

### Changed

- Bump dependencies (quick-xml in particular and chrono).
- Remove travis.

### Fixed

- Several decoding issues in xls and xlsb.
- Wrong decimal parsing.

## [0.18.0] - 2021-02-23

### Added

- Improve conversions from raw data to primitives.
- Replace macro matches! by match expression to reduce MSRV.

### Changed

- Fix two typos in README.

### Fixed

- Allow empty value cells in xlsx.
- Obscure xls parsing errors (#195).

## [0.17.0] - 2021-02-03

### Added

- Use `chunks_exact` instead of chunks where possible.
- Detect date/time formatted cells in XLSX.
- Brute force file detection if extension is not known.
- Support xlsx sheet sizes beyond `u32::MAX`.

### Changed

- Add regression tests that fail with miri.
- Ensure doctest functions actually run.
- Run cargo fmt to fix travis tests.

### Fixed

- Make `to_u32`, `read_slice` safe and sound.
- Security issue #199.
- Fix Float reading for XLSB.

## [0.16.2] - 2020-09-26

### Changed

- Add `deserialize_with` example in README.
- Correct MBSC to MBCS in vba.rs (misspelled before).
- Use 2018 edition paths.

### Fixed

- Skip phonetic run.
- Fix XLS float parsing error.
- Add the ability to read formula values from XLSB.
- Support integral date types.

## [0.16.1] - 2019-11-20

### Added

- Make `Metadata.sheets` (and `Reader.sheet_names`) always return names in
  workbook order.

### Changed

- Fix warnings in tests.

## [0.16.0] - 2019-10-11

### Added

- Deprecate failure and impl `std::error::Error` for all errors.
- Add `dates` feature to enrich `DataType` with date conversions functions.

## [0.15.6] - 2019-08-24

### Added

- Update dependencies.

## [0.15.5] - 2019-07-15

### Fixed

- Wrong bound comparisons.

## [0.15.4] - 2019-04-11

### Added

- Improve deserializer.
- Bump dependencies.

## [0.15.3] - 2018-12-14

### Added

- Add several new convenient fn to `DataType`.
- Add a `Range::range` fn to get sub-ranges.
- Add a new `Range::cells` iterator.
- Implement `DoubleEndedIterator` when possible.
- Add a `Range::get` fn (similar to slice's).

### Changed

- Add some missing `size_hint` impl in iterators.
- Add some `ExactSizeIterator`.

## [0.15.2] - 2018-12-14

### Added

- Consider empty cell as empty str if deserializing to str or String.

## [0.15.1] - 2018-12-13

### Fixed

- Xls - allow sectors ending after eof (truncate them!).

## [0.15.0] - 2018-12-13

### Added

- Codepage/`encoding_rs` for codepage mapping.

## [0.14.10] - 2018-11-23

### Fixed

- Serde map do not stop at first empty value.

## [0.14.9] - 2018-11-23

### Fixed

- Do not return map keys for empty cells. Fixes not working `#[serde(default)]`.

## [0.14.8] - 2018-11-23

### Added

- Bump dependencies.
- Add a `RangeDeserializerBuilder::with_headers` fn to improve serde deserializer.

## [0.14.7] - 2018-10-23

### Added

- Ods, support *text:s* and *text:p*.

## [0.14.6] - 2018-09-20

### Fixed

- Support `MulRk` for xls files.

## [0.14.5] - 2018-08-28

### Changed

- Bump dependencies.

### Fixed

- Properly parse richtext ods files.

## [0.14.4] - 2018-08-28

### Added

- Ods: display sheet names in order.

## [0.14.3] - 2018-08-09

### Added

- Handle 'covered cells' which are behind merge-cells in ODS.

## [0.14.2] - 2018-08-03

### Changed

- Bump dependencies.

### Fixed

- Boolean detection and missing repeated cells in ODS.

## [0.14.1] - 2018-05-08

### Fixed

- Possibility of index out of bound in `get_value` and eventually in Index<(usize, usize)>.

## [0.14.0] - 2018-04-27

### Added

- Have Range `start`/`end` return None if the range is actually empty.
- Have `Range::get_value` return an Option if the index is out of range.

## [0.13.1] - 2018-03-23

### Added

- Make `Range::from_sparse` public.

### Changed

- Bump dependencies.

## [0.13.0] - 2018-01-27

### Added

- Migrate from error-chain to failure.
- More documentation on error.
- Bump dependencies (calamine, `encoding_rs` and zip).
- Process any Read not only Files.

### Changed

- Simplify Reader trait (enable direct Xlsx read etc ...).
- Always initialize at creation.
- Fix various typos.

## [0.12.1] - 2017-11-27

### Added

- Update dependencies.

## [0.12.0] - 2017-10-27

### Added

- Add serde deserialization.

## [0.11.8] - 2017-08-22

### Changed

- Update dependencies, in particular quick-xml 0.9.1.

## [0.11.7] - 2017-07-08

### Changed

- Bump dependencies.

### Fixed

- Add a bound check when decoding cfb.

## [0.11.6] - 2017-07-05

### Changed

- Bump dependencies.
- Ignore .bk files.

## [0.11.5] - 2017-05-12

### Changed

- Bump dependencies.

## [0.11.4] - 2017-05-08

### Changed

- Update to quick-xml 0.7.3 and `encoding_rs` 0.6.6.

## [0.11.3] - 2017-05-05

### Added

- Implement `Display` for `DataType` and `CellTypeError`.
- Add a `CellType` alias trait.

## [0.11.2] - 2017-05-04

### Changed

- Update to quick-xml 0.7.1.

## [0.11.1] - 2017-05-03

### Changed

- Update `encoding_rs` to 0.6.2.
- Add benches and avoid clearing a buffer supposed to be reused.

## [0.11.0] - 2017-04-27

### Added

- Add support for formula parsing/decoding.

### Changed

- Make `Range` generic over its content.

### Fixed

- Convert codepage 21010 as codepage 1200.
- Support `EUC_KR` encoding.

## [0.10.2] - 2017-04-18

### Fixed

- Error while using a singlebyte encoding for xls files (`read_dbcs`).

## [0.10.1] - 2017-04-18

### Fixed

- Error while using a singlebyte encoding for xls files (`short_strings`).

## [0.10.0] - 2017-04-14

### Added

- Support defined names for named ranges.

### Changed

- Better internal logic.

## [0.9.0] - 2017-04-12

### Added

- Add Index/IndexMut for Range.

### Changed

- Rename `Excel` in `Sheets` to accommodate `OpenDocument`.

## [0.8.0] - 2017-04-12

### Added

- Add basic support for `OpenDocument` spreadsheets.
- Force rustfmt on travis checks.

### Changed

- Apply rustfmt.

## [0.7.0] - 2017-03-23

### Changed

- Update dependencies.
- Rustfmt.

### Fixed

- Extend appveyor paths to be able to use curl.
- Extract richtext reading from `read_shared_strings` to `read_string`.
- Enable namespaced xmls when parsing xlsx files.

## [0.6.0] - 2017-03-06

### Changed

- Bump dependencies.
- Move from rust-encoding to `encoding_rs` (faster), loses some decoders.

## [0.5.1] - 2017-03-06

### Changed

- Bump to quick-xml 0.6.0 (supposedly faster).

## [0.5.0] - 2017-02-07

### Added

- Xlsx - support 'inlineStr' elements (`<is>` nodes).

### Changed

- Rustfmt the code.
- Bump dependencies (error-chain 0.8.1, quick-xml 0.5.0).

### Fixed

- Xlsx - support sheetnames prefixed with 'xl/' or '/xl/'.

## [0.4.0] - 2017-01-09

### Added

- Adds a new `worksheet_range_by_index` function.
- Adds new `ErrorKind`s.

### Changed

- Replace `try!` with `?` operator.
- Simplify `search_error` example by using a `run()` function.

## [0.3.3] - 2017-01-09

### Changed

- Update dependencies (error-chain and byteorder).

## [0.3.2] - 2016-11-27

### Changed

- Update dependencies.

## [0.3.1] - 2016-11-17

### Changed

- (xls) preload vba only instead of sheets only.
- (vba) consume cfb in constructor and do not store cfb.

## [0.3.0] - 2016-11-16

### Added

- (all) better `Range` initialization via `Range::from_sparse`.
- (all) several new fn in `Range` (`used_cells`, `start`, `end` ...).

### Changed

- Adds a `range_eq!` macro in tests.

## [0.2.1] - 2016-11-15

### Added

- (xls) early exit if workbook is password protected.

### Fixed

- (xls) allow directory start to empty sector if version = 3.
- (vba) support all project codepage encodings.
- (xls) better decoding based on codepage.
- (xlsb) simplify setting values and early exit when stepping into an invalid
  `BrtRowHdr`.
- (xlsb) fix record length calculation.

## [0.2.0] - 2016-11-14

### Added

- Add new methods for `Range`: `width`, `height`, `is_empty`.

### Changed

- Less `unwrap`s, no unused imports.
- Range bounds is not (`start`, `end`) instead of (`position`, `size`).

### Fixed

- (all) allow range to resize when we try to set a value out of bounds.

## [0.1.3] - 2016-11-11

### Fixed

- (xls) better management of continue record for `rich_extended_strings`.

## [0.1.2] - 2016-11-11

### Fixed

- (all) return error when trying to set out of bound values in `Range`.
- (xls) do a proper encoding when reading cells (force 2 bytes unicode instead of utf8).
- (xls) support continue records.
- (all) allow empty rows iterator.

## [0.1.1] - 2016-11-09

### Fixed

- Remove some development `println!`.

## [0.1.0] - 2016-11-09

### Changed

- First release.
