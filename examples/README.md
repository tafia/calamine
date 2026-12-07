## Intro

This directory contains some example of Calamine usage.

## Examples

- `simple_read.rs`: This is a minimal "hello world" example that demonstrates
  how to open a workbook and read some information from it using the `calamine`
  crate.
- `excel_to_csv.rs`:  An example for using the `calamine` crate to convert an
  Excel file to CSV.
- `search_errors.rs`: Recursively searches a directory for Excel files and
  checks them for errors.
- `cell_stream.rs`: Streams the cells of each worksheet in an XLSX file
  one at a time, without loading the whole worksheet, optionally stopping after
  a number of rows.
- `xlsx_formula_stream.rs`: Streams XLSX cell values and formula text in one
  worksheet pass.
- `xlsx_style_stream.rs`: Streams XLSX cell values and cell styles in one
  worksheet pass.
- `read_hyperlinks.rs`: Reads the hyperlinks defined in an XLSX worksheet,
  either by sheet name or by sheet index.
- `read_cell_styles.rs`: Reads cell style/formatting information (fonts,
  fills, borders, alignment and number formats) from an XLSX worksheet.
- `read_picture_data.rs`: Reads pictures and their metadata from an XLSX file (
  requires the `picture` feature).
- `read_properties.rs`: Reads the workbook properties (including custom
  properties) from an XLS, XLSX, XLSB or ODS file.
- `read_datetime.rs`: Reads date, time, and duration cells from an XLSX file
  and converts them to chrono types (requires the `chrono` feature).
- `read_formulas.rs`: Reads the formulas in an XLSX worksheet together with
  the cached values of the formula cells.
- `read_pivot_tables.rs`: Reads pivot table metadata and the cached source
  data of a pivot table from an XLSX file.
- `read_vba.rs`: Reads the VBA project (references and module source code)
  from a macro-enabled XLSM file.
- `read_merged_regions.rs`: Reads the merged cell regions from the worksheets 
  of an XLSX file.

### Serialization examples

- `deserialize_range.rs`: This example demonstrates the simplest way to
  deserialize a spreadsheet row. An anonymous tuple is read one row at a time
  using [`Range::deserialize`].
- `deserialize_struct.rs`: Shows how to deserialize rows into named structs with
  header-based column matching.
- `deserialize_fallible.rs`: Handles cells that may be empty or contain
  unexpected types during deserialization.
- `deserialize_flatten.rs`: Uses `#[serde(flatten)]` to capture unknown columns
  in a `HashMap`.
- `deserialize_no_headers.rs`: An example of positional deserialization without
  assuming a header row.
- `deserialize_seed.rs`: Demonstrates stateful deserialization using
  [`RowDeserializer`] and [`DeserializeSeed`] for cases where column names are
  only known at runtime or deserialization depends on runtime context.

