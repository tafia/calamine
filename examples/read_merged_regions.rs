//! Demonstrates reading the merged regions from the worksheet of an XLSX
//! file.
//!
//! Run example like this:
//!
//! ```text
//! $ cargo run -q --example read_merged_regions
//! ```
//!
//! A merged region in Excel is a range of cells that have been merged to act
//! as a single cell. It is often used to create headers or titles that span
//! multiple columns or rows. The sample file `tests/merged_range.xlsx`
//! contains two worksheets, each with several merged regions.

use calamine::{open_workbook, Reader, Xlsx};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = "tests/merged_range.xlsx";

    // Open the workbook.
    let mut workbook: Xlsx<_> = open_workbook(path)?;

    // Get the name of all the sheets in the workbook.
    let sheet_names = workbook.sheet_names();

    // Read the merged regions of each worksheet by sheet name. The dimensions
    // of a merged region are given as zero-based (row, column) coordinates of
    // its top-left and bottom-right cells.
    for sheet_name in &sheet_names {
        println!("Merged regions in {sheet_name:?}:  ");
        for dimensions in workbook.merge_cells_by_sheet_name(sheet_name)? {
            println!("  {dimensions:?}");
        }
    }

    // Merged regions can also be read by zero-based sheet index.
    println!("\nMerged regions in sheet 0:  ");
    for dimensions in workbook.merge_cells_by_sheet_id(0)? {
        println!("  {dimensions:?}");
    }

    Ok(())
}
