//! Demonstrates reading worksheet formulas from an XLSX file.
//!
//! Run the example like this:
//!
//! ```text
//! $ cargo run -q --example read_formulas
//! ```
//!
//! The sample file `tests/formulas.issue.xlsx` contains three formula cells.
//! The `worksheet_formula()` method returns the formula text of each cell,
//! while `worksheet_range()` returns the values that were calculated for the
//! formulas when the file was last saved (the "cached" values).
//!
//! This uses the `Reader` trait methods, which work for all the supported
//! file formats. For an XLSX-only alternative that streams the values and
//! formulas in a single pass, see `xlsx_formula_stream.rs`.

use calamine::{open_workbook, Data, Reader, Xlsx};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = "tests/formula.issue.xlsx";

    // Open the workbook.
    let mut workbook: Xlsx<_> = open_workbook(path)?;

    // Read the cached cell values and the formula of the worksheet.
    let values = workbook.worksheet_range("Sheet1")?;
    let formulas = workbook.worksheet_formula("Sheet1")?;

    // The positions returned by used_cells() are relative to the start of the
    // range, so add the range start to get absolute cell positions.
    let (start_row, start_col) = formulas.start().unwrap_or((0, 0));

    // Print the non-empty formulas together with their cached values.
    println!("Formulas in {path:?}:");
    for (row, col, formula) in formulas.used_cells() {
        let row = start_row + row as u32;
        let col = start_col + col as u32;
        let value = values.get_value((row, col)).unwrap_or(&Data::Empty);
        println!("  cell=({row}, {col}) formula={formula:?} value={value:?}");
    }
    Ok(())
}
