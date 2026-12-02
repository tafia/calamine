// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

//! An example of streaming the cells of each worksheet in an xlsx file.
//!
//! The `worksheet_cells_reader()` method reads the cells of a worksheet one at
//! a time, in row order, without loading the whole worksheet into memory via
//! `worksheet_range()`. This method is only available for `xlsx` and `xlsb`
//! files.
//!
//! The example also demonstrates how to stop after a number of rows as a
//! simulated use case.
//!
//! Run the example like this:
//!
//! ```text
//! $ cargo run -q --example cell_stream -- tests/temperature.xlsx
//! ```
//!
//! The arguments are the workbook to read and, optionally, the number of rows
//! to read from each worksheet.

use calamine::{open_workbook, Reader, Xlsx};
use std::env;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut args = env::args().skip(1);
    let path = args
        .next()
        .expect("Expecting a workbook path as first argument");
    let num_rows: u32 = match args.next() {
        Some(num_rows) => num_rows.parse()?,
        None => u32::MAX,
    };

    let mut workbook: Xlsx<_> = open_workbook(&path)?;

    for sheet_name in workbook.sheet_names() {
        println!("{sheet_name}:");
        let mut reader = workbook.worksheet_cells_reader(&sheet_name)?;

        while let Some(cell) = reader.next_cell()? {
            let (row, col) = cell.get_position();
            if row >= num_rows {
                break;
            }

            println!("    ({row}, {col}): {:?}", cell.get_value());
        }
    }

    Ok(())
}
