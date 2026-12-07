//! Demonstrates reading the VBA project from a macro-enabled Excel file.
//!
//! Run the example like this:
//!
//! ``` text
//!  $ cargo run -q --example read_vba
//! ```
//!
//! The sample file `test/vba.xlsm` contains a small VBA project with a
//! module named `testVBA`. The same API also works for XLS and XLSB files.

use calamine::{open_workbook, Reader, Xlsx};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let path = "tests/vba.xlsm";

    // Open the workbook.
    let mut workbook: Xlsx<_> = open_workbook(path)?;

    // Extract the VBA project. Workbooks without macros do not have one.
    let Some(vba) = workbook.vba_project()? else {
        println!("No VBA project found in {path:?}.");
        return Ok(());
    };

    // List the references fothe VBA project, such as the object libraries that
    // the macros use.
    println!("References in the VBA project of {path:?}:");
    for reference in vba.get_references() {
        println!("  name={} path={:?}", reference.name, reference.path);
    }

    // List the modules of the VBA project and print their source code. The
    // module sources is MBCS encoded in the file and is converted to UTF-8.
    for name in vba.get_module_names() {
        println!();
        println!("Module {name:?}:");
        println!("{}", vba.get_module(name)?);
    }
    Ok(())
}
