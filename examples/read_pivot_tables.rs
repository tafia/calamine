//! Demonstrates reading PivotTable metadata and PivotCache data from an XLSX
//! file.
//!
//! Run the example like this:
//!
//! ```text
//! $ cargo run -q --example read_pivot_tables
//! ```
//!
//! The sample file `tests/pivots.xlsx` contains five pivot tables across four
//! worksheets. Pivot table names are only unique within a worksheet, so a
//! pivot table is identified by its worksheet name and pivot table name
//! together.

use calamine::{open_workbook, Xlsx};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = "tests/pivots.xlsx";

    // Open the workbook.
    let mut workbook: Xlsx<_> = open_workbook(path)?;

    // This must be called before reading any pivot table data.
    let pivot_tables = workbook.pivot_tables()?;

    // List the pivot tables in the workbook by worksheet name and pivot table
    // name.
    println!("Pivot tables in {path:?}:");
    for (sheet_name, pivot_table_name) in pivot_tables.get_pivot_tables_by_name_and_sheet() {
        println!("sheet={sheet_name} pivot_table={pivot_table_name}");
    }

    // Read the cached source data of one pivot table. The first row contains
    // the field names of the pivot cache.
    println!("\nData for 'PivotTable1' on 'PivotSheet1':");
    for row in workbook.pivot_table_data(&pivot_tables, "PivotSheet1", "PivotTable1")? {
        let row = row?;
        println!("{row:?}");
    }

    Ok(())
}
