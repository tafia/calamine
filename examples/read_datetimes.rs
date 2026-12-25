//! Demonstrates reading date, time, and duration cells from an XLSX file and
//! converting them to chrono types using the `chrono` feature.
//!
//! Excel stores dates, times and durations as serial numbers. Calamine
//! exposes such cells as [`Data::DateTime`] values wrapping an
//! [`ExcelDateTime`], which carries the raw serial values and whether the
//! cell is formatted as a datetime or as a duration.
//!
//! Run the example like this (the `chrono` feature must be enabled):
//!
//! ```text
//! $ cargo run -q --example read_datetimes --features chrono
//! ```
//!
//! The sample file `tests/date.xlsx` contains two date cells (2021-01-01 and
//! 2021-01-02, with the `yyyy-mm-dd` number format) and one duration cell
//! (255:10:10 with the `[hh]:mm:ss` number format).

use calamine::{open_workbook, Data, DataType, Reader, Xlsx};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = "tests/date.xlsx";

    // Open the workbook and read the first worksheet.
    let mut workbook: Xlsx<_> = open_workbook(path)?;
    let range = workbook
        .worksheet_range_at(0)
        .ok_or("the workbook has no worksheets")??;

    println!("Date and time cells in {path:?}:");

    // Find the date/time cells in the range.
    for (row, col, cell) in range.cells() {
        let Data::DateTime(excel_datetime) = cell else {
            continue;
        };

        // Every Data::DateTime cell carries the raw Excel serial value and a
        // flag that says whether the cell is formatted as a datetime or as a
        // duration.
        println!(
            "\n({row}, {col}) contains the serial value {}.",
            excel_datetime.as_f64()
        );

        if excel_datetime.is_datetime() {
            // Datetime cells convert to a chrono::NaiveDateTime, or to a
            // chrono::NaiveDate or chrono::NaiveTime via the DataType trait.
            println!("  is_datetime() = true");
            println!("  as_datetime() = {:?}", cell.as_datetime());
            println!("  as_date() = {:?}", cell.as_date());
            println!("  as_time() = {:?}", cell.as_time());
        } else if excel_datetime.is_duration() {
            // Duration cells convert to a chrono::Duration.
            println!("  is_duration() = true");
            println!("  as_duration() = {:?}", cell.as_duration());
        }
    }
    Ok(())
}
