// SPDX-License-Identifier: MIT
//
// Copyright 2016-2026, Johann Tuffe.

use calamine::vba::Reference;
use calamine::Data::{Bool, DateTime, DateTimeIso, DurationIso, Empty, Error, Float, Int, String};
use calamine::{
    open_workbook, open_workbook_auto, BorderStyle, Color, DataRef, DataType, Dimensions,
    ExcelDateTime, ExcelDateTimeType, HeaderRow, HorizontalAlignment, Ods, Range, Reader,
    ReaderRef, Sheet, SheetType, SheetVisible, TextRotation, UnderlineStyle, VerticalAlignment,
    Xls, XlsError, Xlsb, Xlsx, XlsxFormulaMetadata,
};
use calamine::{CellErrorType::*, Data};
use std::fs::File;
use std::io::{BufReader, Cursor};
use std::sync::Once;

static INIT: Once = Once::new();

fn test_path(name: &str) -> std::string::String {
    format!("tests/{name}")
}

/// Setup function that is only run once, even if called multiple times.
fn wb<R: Reader<BufReader<File>>>(name: &str) -> R {
    INIT.call_once(|| {
        env_logger::init();
    });
    let path = test_path(name);
    open_workbook(&path).expect(&path)
}

macro_rules! range_eq {
    ($range:expr, $right:expr) => {
        range_eq!($range, $right, "")
    };
    ($range:expr, $right:expr, $context:expr) => {
        assert_eq!(
            $range.get_size(),
            ($right.len(), $right[0].len()),
            "Size mismatch{}",
            $context
        );
        for (i, (rl, rr)) in $range.rows().zip($right.iter()).enumerate() {
            for (j, (cl, cr)) in rl.iter().zip(rr.iter()).enumerate() {
                assert_eq!(cl, cr, "Mismatch at position ({}, {}){}", i, j, $context);
            }
        }
    };
}

#[test]
fn test_xlsx_rows_split() {
    // Test that a range with several rows is read with the rows split
    // correctly. See issue #2.
    let mut excel: Xlsx<_> = wb("issues.xlsx");
    let range = excel.worksheet_range("issue2").unwrap();
    range_eq!(
        range,
        [
            [Float(1.), String("a".to_string())],
            [Float(2.), String("b".to_string())],
            [Float(3.), String("c".to_string())]
        ]
    );
}

#[test]
fn test_xlsm_single_row_sheet() {
    // Test that a sheet with only one row is read. See issue #3.
    let mut excel: Xlsx<_> = wb("single_row_sheet.xlsm");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(range, [[Float(1.), String("a".to_string())]]);
}

#[test]
fn test_xlsx_float_with_zero_precision_format() {
    // Test that a float in a cell with a zero precision number format keeps its
    // value. See issue #5.
    let mut excel: Xlsx<_> = wb("issues.xlsx");
    let range = excel.worksheet_range("issue5").unwrap();
    range_eq!(range, [[Float(0.5)]]);
}

#[test]
fn test_xlsx_formula_cell_values() {
    // Test that cells containing formulas return their cached values.
    // See issue #6.
    let mut excel: Xlsx<_> = wb("issues.xlsx");
    let range = excel.worksheet_range("issue6").unwrap();
    range_eq!(
        range,
        [
            [Float(1.)],
            [Float(2.)],
            [String("ab".to_string())],
            [Bool(false)]
        ]
    );
}

#[test]
fn test_xlsx_error_cell_values() {
    // Test that cells with Excel error values are read as the matching
    // CellErrorType.
    let mut excel: Xlsx<_> = wb("errors.xlsx");
    let range = excel.worksheet_range("Feuil1").unwrap();
    range_eq!(
        range,
        [
            [Error(Div0)],
            [Error(Name)],
            [Error(Value)],
            [Error(Null)],
            [Error(Ref)],
            [Error(Num)],
            [Error(NA)]
        ]
    );
}

#[test]
fn test_xlsx_rich_text_shared_strings() {
    // Test that shared strings with rich text runs are read as plain strings.
    // See issue #9.
    let mut excel: Xlsx<_> = wb("rich_text_shared_strings.xlsx");
    let range = excel.worksheet_range("Feuil1").unwrap();
    range_eq!(
        range,
        [
            [String("test1".to_string())],
            [String("test2 other".to_string())],
            [String("test3 aaa".to_string())],
            [String("test4".to_string())]
        ]
    );
}

#[test]
fn test_xlsm_vba() {
    // Test that the VBA project module source is read from an xlsm file.
    let mut excel: Xlsx<_> = wb("vba.xlsm");
    let vba = excel.vba_project().unwrap().unwrap();
    assert_eq!(
        vba.get_module("testVBA").unwrap(),
        "Attribute VB_Name = \"testVBA\"\r\nPublic Sub test()\r\n    MsgBox \"Hello from \
         vba!\"\r\nEnd Sub\r\n"
    );
}

#[test]
fn test_xls_vba() {
    // Test that the VBA project module source is read from an xls file.
    let mut excel: Xls<_> = wb("vba.xls");
    let vba = excel.vba_project().unwrap().unwrap();
    assert_eq!(
        vba.get_module("testVBA").unwrap(),
        "Attribute VB_Name = \"testVBA\"\r\nPublic Sub test()\r\n    MsgBox \"Hello from \
         vba!\"\r\nEnd Sub\r\n"
    );
}

#[test]
fn test_xlsb_range_values() {
    // Test that a range of numbers and strings is read from an xlsb file.
    let mut excel: Xlsb<_> = wb("issues.xlsb");
    let range = excel.worksheet_range("issue2").unwrap();
    range_eq!(
        range,
        [
            [Float(1.), String("a".to_string())],
            [Float(2.), String("b".to_string())],
            [Float(3.), String("c".to_string())]
        ]
    );
}

#[test]
fn test_xls_range_values_and_vba() {
    // Test that a range of numbers and strings, and the VBA project references
    // and module names, are read from an xls file.
    let mut excel: Xls<_> = wb("issues.xls");
    let range = excel.worksheet_range("issue2").unwrap();
    range_eq!(
        range,
        [
            [Float(1.), String("a".to_string())],
            [Float(2.), String("b".to_string())],
            [Float(3.), String("c".to_string())]
        ]
    );
    let vba = excel.vba_project().unwrap().unwrap();
    let references = vba.get_references();
    assert_eq!(
        references,
        [
            Reference {
                name: "stdole".to_string(),
                description: "OLE Automation".to_string(),
                path: "C:\\Windows\\SysWOW64\\stdole2.tlb".into(),
            },
            Reference {
                name: "Office".to_string(),
                description: "Microsoft Office 16.0 Object Library".to_string(),
                path: "C:\\Program Files (x86)\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL"
                    .into(),
            },
        ]
    );
    assert_eq!(
        vba.get_module_names(),
        [
            "Sheet1",
            "Sheet2",
            "Sheet3",
            "Sheet4",
            "ThisWorkbook",
            "testVBA",
        ]
    );
}

// Test that a large xls file is read. Ignored because the file is too large to
// be committed. See issue #195.
#[ignore]
#[test]
fn test_xls_large_file() {
    let mut excel: Xls<_> = wb("JLCPCB SMT Parts Library(20210204).xls");
    let range = excel
        .worksheet_range("JLCPCB SMT Parts Library")
        .expect("error in wks range");
    assert_eq!(range.get_size(), (52046, 12));
}

#[test]
fn test_ods_data_types() {
    // Test that the ods data types, a range with several rows and a float with
    // a zero precision format are read.
    let mut excel: Ods<_> = wb("issues.ods");
    let range = excel.worksheet_range("datatypes").unwrap();
    range_eq!(
        range,
        [
            [Float(1.)],
            [Float(1.5)],
            [String("ab".to_string())],
            [Bool(false)],
            [String("test".to_string())],
            [DateTimeIso("2016-10-20T00:00:00".to_string())]
        ]
    );

    let range = excel.worksheet_range("issue2").unwrap();
    range_eq!(
        range,
        [
            [Float(1.), String("a".to_string())],
            [Float(2.), String("b".to_string())],
            [Float(3.), String("c".to_string())]
        ]
    );

    let range = excel.worksheet_range("issue5").unwrap();
    range_eq!(range, [[Float(0.5)]]);
}

#[test]
fn test_ods_row_with_whitespace() {
    // Test that XML whitespace between cells preserves their values and text spacing.
    let mut ods: Ods<_> = wb("ods-row-whitespace.ods");
    let sheets = [
        "Compact",
        "Indented",
        "Space",
        "Tab",
        "Carriage return",
        "Line feed",
        "Mixed",
    ];
    assert_eq!(ods.sheet_names(), sheets);
    for sheet in sheets {
        let range = ods.worksheet_range(sheet).unwrap();
        range_eq!(
            range,
            [[String("  INV-SEC-1  ".into()), Float(125.5), Bool(true)]]
        );
    }
}

#[test]
fn test_ods_read_errors() {
    // Test that ordinary text and non-XML whitespace between cells are rejected.
    assert!(matches!(
        open_workbook::<Ods<_>, _>(test_path("ods-row-unexpected-text.ods")),
        Err(calamine::OdsError::Mismatch {
            expected: "table-cell",
            ..
        })
    ));
    assert!(matches!(
        open_workbook::<Ods<_>, _>(test_path("ods-row-non-xml-whitespace.ods")),
        Err(calamine::OdsError::Mismatch {
            expected: "table-cell",
            ..
        })
    ));
}

#[test]
fn test_ods_covered_cells() {
    // Test that an ods sheet with covered table cells reads the visible cell
    // values.
    let mut excel: Ods<_> = wb("covered.ods");
    let range = excel.worksheet_range("sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("a1".to_string())],
            [String("a2".to_string())],
            [String("a3".to_string())],
        ]
    );
}

#[test]
fn test_ods_cached_error_text() {
    // Test that ods formula cells return their cached error text or value and
    // that the formulas are read.
    let mut excel: Ods<_> = wb("cached_error_text.ods");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [Error(Div0)],
            [Error(Div0)],
            [String("".to_string())],
            [Error(Other("cached".to_string()))],
        ]
    );
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formulas, [["of:=1/0"]; 4]);
}

#[test]
fn test_ods_error_values() {
    // Test that ods error cells are read as error values. The errors are stored
    // as the text that LibreOffice displays, so the error values that aren't
    // recognized, including those in other languages, are read with their text.
    // See issue #355.
    let mut excel: Ods<_> = wb("ods_error_values_en.ods");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [Error(Div0)],
            [Error(NA)],
            [Error(Name)],
            [Error(Other("Err:509".to_string()))],
            [Error(Num)],
            [Error(Other("Err:502".to_string()))],
            [Error(Value)],
        ]
    );

    let mut excel: Ods<_> = wb("ods_error_values_de.ods");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [Error(Div0)],
            [Error(Other("#NV".to_string()))],
            [Error(Name)],
            [Error(Other("Fehler:509".to_string()))],
            [Error(Other("#ZAHL!".to_string()))],
            [Error(Other("Fehler:502".to_string()))],
            [Error(Other("#WERT!".to_string()))],
        ]
    );

    // Excel writes the error values in English, with a different value type.
    let mut excel: Ods<_> = wb("ods_error_values_excel.ods");
    let range = excel.worksheet_range("Errors").unwrap();
    range_eq!(
        range,
        [
            [String("case".to_string()), String("formula".to_string())],
            [String("div0".to_string()), Error(Div0)],
            [String("na".to_string()), Error(NA)],
            [String("num".to_string()), Error(Num)],
            [String("value".to_string()), Error(Value)],
            [String("null".to_string()), Error(Null)],
            [String("name".to_string()), Error(Name)],
            [String("ref_literal".to_string()), Error(Ref)],
            [String("ref_indirect".to_string()), Error(Ref)],
            [String("calc".to_string()), Error(Value)],
            [String("spill".to_string()), Error(Value)],
            [String("spill_blocker".to_string()), String("x".to_string())],
            [String("text_na".to_string()), String("#N/A".to_string())],
            [
                String("text_div0".to_string()),
                String("#DIV/0!".to_string())
            ],
            [
                String("formula_text_na".to_string()),
                String("#N/A".to_string())
            ],
            [String("number".to_string()), Float(1.5)],
        ]
    );
}

#[test]
fn test_ods_special_cells() {
    // Test that ods cells with line breaks and repeated, leading or trailing
    // spaces are read as written.
    let mut excel: Ods<_> = wb("special_cells.ods");
    let range = excel.worksheet_range("sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("Split\nLine".to_string())],
            [String("Value  With spaces".to_string())],
            [String("Value   With 3 spaces".to_string())],
            [String(" Value   With spaces before and after ".to_string())],
            [String(
                "  Value   With 2 spaces before and after  ".to_string()
            )],
        ]
    );
}

#[test]
fn test_xlsx_special_chars() {
    // Test that cells with XML special characters and non-ASCII text are read
    // from an xlsx file.
    let mut excel: Xlsx<_> = wb("issues.xlsx");
    let range = excel.worksheet_range("spc_chrs").unwrap();
    range_eq!(
        range,
        [
            [String("&".to_string())],
            [String("<".to_string())],
            [String(">".to_string())],
            [String("aaa ' aaa".to_string())],
            [String("\"".to_string())],
            [String("☺".to_string())],
            [String("֍".to_string())],
            [String("àâéêèçöïî«»".to_string())]
        ]
    );
}

#[test]
fn test_xlsb_special_chars() {
    // Test that cells with XML special characters and non-ASCII text are read
    // from an xlsb file.
    let mut excel: Xlsb<_> = wb("issues.xlsb");
    let range = excel.worksheet_range("spc_chrs").unwrap();
    range_eq!(
        range,
        [
            [String("&".to_string())],
            [String("<".to_string())],
            [String(">".to_string())],
            [String("aaa ' aaa".to_string())],
            [String("\"".to_string())],
            [String("☺".to_string())],
            [String("֍".to_string())],
            [String("àâéêèçöïî«»".to_string())]
        ]
    );
}

#[test]
fn test_ods_special_chars() {
    // Test that cells with XML special characters and non-ASCII text are read
    // from an ods file.
    let mut excel: Ods<_> = wb("issues.ods");
    let range = excel.worksheet_range("spc_chrs").unwrap();
    range_eq!(
        range,
        [
            [String("&".to_string())],
            [String("<".to_string())],
            [String(">".to_string())],
            [String("aaa ' aaa".to_string())],
            [String("\"".to_string())],
            [String("☺".to_string())],
            [String("֍".to_string())],
            [String("àâéêèçöïî«»".to_string())]
        ]
    );
}

// Test that simple XML entities are decoded. A2 is `&#xA;` (a newline character
// reference) which, without xml:space="preserve", is trimmed like any other
// edge whitespace.
#[test]
fn test_xlsx_decode_xml_entities() {
    let mut excel: Xlsx<_> = wb("encoded_entities.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(range.get_value((0, 0)), Some(&String("&".to_string())));
    assert_eq!(range.get_value((1, 0)), Some(&String("".to_string())));
}

// Test that Excel XML escapes in a cell string are unescaped. Excel encodes a
// character like "\r" as "_x000D_" and in turn escapes the literal string
// "_x000D_" as "_x005F_x000D_". See issue #469.
#[test]
fn test_xlsx_unescape_excel_xml() {
    let mut excel: Xlsx<_> = wb("has_x000D_.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&String("ABC\r\nDEF".to_string()))
    );

    // Test a file with an inline string.
    let mut excel: Xlsx<_> = wb("has_x000D_inline.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&String("ABC\r\nDEF".to_string()))
    );

    // Test a file with a formula whose cached string result is escaped.
    let mut excel: Xlsx<_> = wb("has_x000D_str.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&String("ABC\r\nDEF".to_string()))
    );
}

#[test]
fn test_ods_partial_richtext() {
    // Test that an ods cell with partial rich text formatting is read as one
    // string.
    let mut excel: Ods<_> = wb("richtext_issue.ods");
    let range = excel.worksheet_range("datatypes").unwrap();
    range_eq!(range, [[String("abc".to_string())]]);
}

#[test]
fn test_xlsx_richtext_namespaced() {
    // Test that rich text in inline and shared strings is read when the
    // elements use a namespace prefix.
    let mut excel: Xlsx<_> = wb("richtext-namespaced.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [[
            String("inline string\nLine 2\nLine 3".to_string()),
            Empty,
            Empty,
            Empty,
            Empty,
            Empty,
            Empty,
            String("shared string\nLine 2\nLine 3".to_string())
        ]]
    );
}

#[test]
fn test_xlsx_defined_names() {
    // Test that defined names are read from an xlsx file.
    let excel: Xlsx<_> = wb("issues.xlsx");
    let mut defined_names = excel.defined_names().to_vec();
    defined_names.sort();
    assert_eq!(
        defined_names,
        [
            ("MyBrokenRange".to_string(), "Sheet1!#REF!".to_string()),
            ("MyDataTypes".to_string(), "datatypes!$A$1:$A$6".to_string()),
            ("OneRange".to_string(), "Sheet1!$A$1".to_string()),
        ]
    );
}

#[test]
fn test_xlsb_defined_names() {
    // Test that defined names are read from an xlsb file.
    let excel: Xlsb<_> = wb("issues.xlsb");
    let mut defined_names = excel.defined_names().to_vec();
    defined_names.sort();
    assert_eq!(
        defined_names,
        [
            ("MyBrokenRange".to_string(), "Sheet1!#REF!".to_string()),
            ("MyDataTypes".to_string(), "datatypes!$A$1:$A$6".to_string()),
            ("OneRange".to_string(), "Sheet1!$A$1".to_string()),
        ]
    );
}

#[test]
fn test_xls_defined_names() {
    // Test that defined names, and the VBA project references and module names,
    // are read from an xls file.
    let mut excel: Xls<_> = wb("issues.xls");
    let mut defined_names = excel.defined_names().to_vec();
    defined_names.sort();
    assert_eq!(
        defined_names,
        [
            ("MyBrokenRange".to_string(), "Sheet1!#REF!".to_string()),
            ("MyDataTypes".to_string(), "datatypes!$A$1:$A$6".to_string()),
            ("OneRange".to_string(), "Sheet1!$A$1".to_string()),
        ]
    );
    let vba = excel.vba_project().unwrap().unwrap();
    let references = vba.get_references();
    assert_eq!(
        references,
        [
            Reference {
                name: "stdole".to_string(),
                description: "OLE Automation".to_string(),
                path: "C:\\Windows\\SysWOW64\\stdole2.tlb".into(),
            },
            Reference {
                name: "Office".to_string(),
                description: "Microsoft Office 16.0 Object Library".to_string(),
                path: "C:\\Program Files (x86)\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL"
                    .into(),
            },
        ]
    );
    assert_eq!(
        vba.get_module_names(),
        [
            "Sheet1",
            "Sheet2",
            "Sheet3",
            "Sheet4",
            "ThisWorkbook",
            "testVBA",
        ],
    );
}

#[test]
fn test_ods_defined_names() {
    // Test that defined names are read from an ods file.
    let excel: Ods<_> = wb("issues.ods");
    let mut defined_names = excel.defined_names().to_vec();
    defined_names.sort();
    assert_eq!(
        defined_names,
        [
            (
                "MyBrokenRange".to_string(),
                "of:=[Sheet1.#REF!]".to_string(),
            ),
            (
                "MyDataTypes".to_string(),
                "datatypes.$A$1:datatypes.$A$6".to_string(),
            ),
            ("OneRange".to_string(), "Sheet1.$A$1".to_string()),
        ]
    );
}

#[test]
fn test_all_defined_names_metadata() {
    // Test that the scope and visibility of the defined names are read from
    // each file format, with the same names and formulas as defined_names().
    // The xls, xlsx and ods files were saved by LibreOffice with a workbook
    // name, and with a name local to each of the two worksheets that refers to
    // cell A1 of that worksheet. See issue #789.
    let test_files = [
        "workbook_metadata.xls",
        "workbook_metadata.xlsx",
        "workbook_metadata.ods",
    ];
    for test_file in test_files {
        let workbook = open_workbook_auto(test_path(test_file)).unwrap();
        let defined_names = workbook.defined_names_metadata();

        let names_and_formulas: Vec<_> = defined_names
            .iter()
            .map(|defined_name| (defined_name.name.clone(), defined_name.formula.clone()))
            .collect();
        assert_eq!(names_and_formulas, workbook.defined_names(), "{test_file}");

        let mut scopes: Vec<_> = defined_names
            .iter()
            .map(|defined_name| {
                (
                    defined_name.name.as_str(),
                    defined_name.scope,
                    defined_name.hidden,
                )
            })
            .collect();
        scopes.sort();
        assert_eq!(
            scopes,
            [
                ("global_value", None, false),
                ("sheet_value", Some(0), false),
                ("sheet_value", Some(1), false),
            ],
            "{test_file}"
        );

        // The scope is the index of the worksheet in the sheet names.
        let sheet_names = workbook.sheet_names();
        for defined_name in defined_names {
            if let Some(scope) = defined_name.scope {
                let formula = &defined_name.formula;
                assert!(
                    formula.contains(&sheet_names[scope]),
                    "{test_file}: {formula}"
                );
            }
        }
    }
}

#[test]
fn test_xlsx_defined_names_metadata() {
    // Test that the filter names that Excel creates for each worksheet are
    // read as hidden names local to the worksheet. See issue #789.
    let excel: Xlsx<_> = wb("EMSI_JobChange_UK.xlsx");
    let defined_names: Vec<_> = excel
        .defined_names_metadata()
        .iter()
        .map(|defined_name| {
            (
                defined_name.name.as_str(),
                defined_name.formula.as_str(),
                defined_name.scope,
                defined_name.hidden,
            )
        })
        .collect();
    assert_eq!(
        defined_names,
        [
            (
                "_xlnm._FilterDatabase",
                "'1 digit'!$A$1:$F$305",
                Some(0),
                true
            ),
            (
                "_xlnm._FilterDatabase",
                "'2 digit'!$A$1:$H$1333",
                Some(1),
                true
            ),
        ]
    );
}

#[test]
fn test_xlsx_defined_names_out_of_range_scope() {
    // An out-of-range localSheetId in a malformed file must be normalized to
    // None rather than returning an index past sheet_names().len().
    use std::io::Write;
    use zip::write::SimpleFileOptions;
    use zip::ZipWriter;

    let mut bytes = Cursor::new(Vec::new());
    {
        let mut zip = ZipWriter::new(&mut bytes);
        let opts = SimpleFileOptions::default();

        zip.start_file("_rels/.rels", opts).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )
        .unwrap();

        zip.start_file("xl/workbook.xml", opts).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
  <definedNames>
    <definedName name="valid_local" localSheetId="1">Sheet2!$A$1</definedName>
    <definedName name="oob_local" localSheetId="7" hidden="true">Sheet1!$A$1</definedName>
  </definedNames>
</workbook>"#,
        )
        .unwrap();

        zip.start_file("xl/_rels/workbook.xml.rels", opts).unwrap();
        zip.write_all(
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"#,
        )
        .unwrap();

        zip.finish().unwrap();
    }

    bytes.set_position(0);
    let excel: Xlsx<_> = Xlsx::new(bytes).unwrap();
    let defined_names: Vec<_> = excel
        .defined_names_metadata()
        .iter()
        .map(|d| (d.name.as_str(), d.scope, d.hidden))
        .collect();
    assert_eq!(
        defined_names,
        [("valid_local", Some(1), false), ("oob_local", None, true)]
    );
}

#[test]
fn test_xlsb_defined_names_metadata() {
    // Test that the scope and visibility of the defined names are read from
    // xlsb files. The workbook_metadata.xlsb file is issues.xlsb with the
    // BrtName records edited by hand so that MyDataTypes is hidden and
    // OneRange is local to the second worksheet. Excel saves the names of
    // newer functions, like `_xlfn.SINGLE`, as hidden names. See issue #789.
    let excel: Xlsb<_> = wb("workbook_metadata.xlsb");
    let defined_names: Vec<_> = excel
        .defined_names_metadata()
        .iter()
        .map(|defined_name| {
            (
                defined_name.name.as_str(),
                defined_name.formula.as_str(),
                defined_name.scope,
                defined_name.hidden,
            )
        })
        .collect();
    assert_eq!(
        defined_names,
        [
            ("MyBrokenRange", "Sheet1!#REF!", None, false),
            ("MyDataTypes", "datatypes!$A$1:$A$6", None, true),
            ("OneRange", "Sheet1!$A$1", Some(1), false),
        ]
    );

    let excel: Xlsb<_> = wb("formula_error_values.xlsb");
    let defined_names: Vec<_> = excel
        .defined_names_metadata()
        .iter()
        .map(|defined_name| {
            (
                defined_name.name.as_str(),
                defined_name.scope,
                defined_name.hidden,
            )
        })
        .collect();
    assert_eq!(
        defined_names,
        [("_xlfn.SINGLE", None, true), ("NOSUCHFUNC", None, false)]
    );
}

#[test]
fn test_xls_defined_names_metadata() {
    // Test that the scope and visibility of the defined names are read from an
    // xls file with hidden names that are local to a worksheet or that apply
    // to the whole workbook. See issue #789.
    let excel: Xls<_> = wb("optional_records.xls");
    let metadata = |name: &str| {
        excel
            .defined_names_metadata()
            .iter()
            .find(|defined_name| defined_name.name == name)
            .map(|defined_name| (defined_name.scope, defined_name.hidden))
    };
    assert_eq!(metadata("_Order1"), Some((Some(0), true)));
    assert_eq!(metadata("DTITLE"), Some((None, false)));
    assert_eq!(metadata("wrn.RollDetail."), Some((None, true)));
}

#[test]
fn test_xls_sheet_names() {
    // Test that the sheet names are parsed from an xls file.
    let excel: Xls<_> = wb("sheet_name_parsing.xls");
    assert_eq!(excel.sheet_names(), &["Sheet1"]);
}

#[test]
fn test_xls_biff8_strings_ignore_codepage() {
    // Test that BIFF8 strings are read as UTF-16 when the CODEPAGE record is
    // not 1200. This file has CODEPAGE 1252.
    let mut excel: Xls<_> = wb("sheet_name_parsing.xls");
    let range = excel.worksheet_range("Sheet1").unwrap();
    let row = &range.rows().next().unwrap()[1..5];
    assert_eq!(
        row,
        [
            String("Orginaltitel".to_string()),
            String("År".to_string()),
            String("Regissör".to_string()),
            String("Ditt betyg".to_string()),
        ]
    );
}

#[test]
fn test_xls_read_from_memory() {
    // Test that an xls file is read from an in-memory buffer.
    const DATA_XLS: &[u8] = include_bytes!("sheet_name_parsing.xls");
    let reader = Cursor::new(DATA_XLS);
    let excel = Xls::new(reader).unwrap();
    assert_eq!(excel.sheet_names(), &["Sheet1"]);
}

#[test]
fn test_xlsm_vba_references() {
    // Test that the VBA project reference names are read from an xlsm file.
    let mut excel: Xlsx<_> = wb("vba.xlsm");
    let vba = excel.vba_project().unwrap().unwrap();
    let references = vba.get_references();
    let names = references.iter().map(|r| &*r.name).collect::<Vec<&str>>();
    assert_eq!(names, ["stdole", "Office"]);
}

#[test]
fn test_xlsx_formula() {
    // Test that worksheet formulas are read from every sheet of an xlsx file
    // and that a formula using a defined name is read as written.
    let mut excel: Xlsx<_> = wb("issues.xlsx");
    let sheets = excel.sheet_names().to_owned();
    for s in sheets {
        let _ = excel.worksheet_formula(&s).unwrap();
    }

    let formula = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formula, [["B1+OneRange".to_string()]]);
}

#[test]
fn test_xls_formula_biff3_and_biff4_records() {
    // Test that formulas in records with the BIFF3 (0x0206) and BIFF4 (0x0406)
    // record numbers are read, and that a string result stays in its own cell.
    for file in ["formula_biff3_records.xls", "formula_biff4_records.xls"] {
        let mut excel: Xls<_> = wb(file);
        let range = excel.worksheet_range("Sheet1").unwrap();
        range_eq!(
            range,
            [
                [Int(2), Float(4.)],
                [Int(3), String("2x3".to_string())],
                [Empty, Bool(false)],
                [
                    Empty,
                    DateTime(ExcelDateTime::new(
                        46056.0,
                        ExcelDateTimeType::DateTime,
                        false
                    ))
                ],
            ]
        );

        let formulas = excel.worksheet_formula("Sheet1").unwrap();
        range_eq!(
            formulas,
            [["A1*2"], ["A1&\"x\"&A2"], ["A1>A2"], ["DATE(2026,A1,A2)"]]
        );
    }
}

#[test]
fn test_xlsb_formula_reference_operators() {
    // Test that xlsb formulas that use the intersection and union reference
    // operators are read.
    let mut excel: Xlsb<_> = wb("formula_reference_operators.xlsb");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["$A$1:$A$2 $B$1:$B$2"],
            ["SUM($A$1:$B$2 $B$1:$C$3)"],
            ["$A$1:$C$1 $B$1:$B$3"],
            ["SUM(($A$1,$C$3))"],
            ["SUM(($A$1:$A$2,$C$1:$C$2))"],
            ["SUM($A$1:$C$3 ($A$1,$C$3))"],
            ["SUM($A$1:$C$3 OFFSET($A$1,1,1))"],
        ]
    );
}

#[test]
fn test_xlsb_formula_choose() {
    // Test that xlsb CHOOSE() formulas are read whatever their number of
    // choices.
    let mut excel: Xlsb<_> = wb("formula_choose.xlsb");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["CHOOSE(1,\"a\")"],
            ["CHOOSE(2,\"a\",\"b\")"],
            ["CHOOSE(3,\"a\",\"b\",\"c\")"],
            ["CHOOSE(4,\"a\",\"b\",\"c\",\"d\")"],
        ]
    );
}

#[test]
fn test_xlsb_formula_function_arguments() {
    // Test that xlsb formulas with MMULT(), LENB() and CONVERT(), which are
    // stored without their number of arguments, are read, and that the other
    // formulas of the sheet are too.
    let mut excel: Xlsb<_> = wb("formula_function_arguments.xlsb");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["A1+A2"],
            ["CONVERT(A1,\"m\",\"km\")"],
            ["LENB(\"abc\")"],
            ["SUM(MMULT(A1:B2,A1:B2))"],
            ["A1*2"],
        ]
    );
}

#[test]
fn test_xlsb_formula() {
    // Test that worksheet formulas are read from every sheet of an xlsb file
    // and that a formula using a defined name is read as written.
    let mut excel: Xlsb<_> = wb("issues.xlsb");
    let sheets = excel.sheet_names().to_owned();
    for s in sheets {
        let _ = excel.worksheet_formula(&s).unwrap();
    }

    let formula = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formula, [["B1+OneRange".to_string()]]);
}

#[test]
fn test_xls_formula_utf16_string() {
    // Test that a PtgStr operand stored as UTF-16 (fHighByte = 1) is read as 2
    // bytes per character. "舗" (U+8217) is encoded as `17 82`, which used to be
    // misread as another PtgStr (0x17) of 0x82 characters and panicked.
    let mut excel: Xls<_> = wb("formula-utf16-string.xls");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [[String("店舗".to_string()), Float(100.), Float(100.)]]
    );

    let formula = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formula, [["IF(A1=\"店舗\",B1,0)".to_string()]]);
}

#[test]
fn test_strings_starting_with_byte_order_mark() {
    // Test that UTF-16 strings in xlsb and xls files are read as written when
    // they start with U+FEFF, U+FFFE or bytes that look like a UTF-8 byte order
    // mark ("믯¿"), and match the xlsx file saved from the same workbook.
    for test_file in ["string_bom.xlsx", "string_bom.xlsb", "string_bom.xls"] {
        let mut workbook = open_workbook_auto(test_path(test_file)).unwrap();
        let range = workbook.worksheet_range("Sheet1").unwrap();
        let values: Vec<_> = range.rows().skip(1).map(|row| row[1].clone()).collect();
        assert_eq!(
            values,
            [
                String("\u{feff}abc".to_string()),
                String("\u{fffe}abc".to_string()),
                String("믯¿abc".to_string()),
                String("abc".to_string()),
                String("\u{feff}abc".to_string()),
            ],
            "{test_file}"
        );

        let formula = workbook.worksheet_formula("Sheet1").unwrap();
        assert_eq!(
            formula.get_value((5, 1)),
            Some(&"\"\u{feff}abc\"".to_string()),
            "{test_file}"
        );
    }
}

#[test]
fn test_xlsb_formula_references() {
    // Test that relative, absolute and mixed cell and area references, on the
    // same sheet and on another sheet, are read from xlsb formulas.
    let mut excel: Xlsb<_> = wb("formula_references.xlsb");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["A1"],
            ["$A$1"],
            ["$A1"],
            ["A$1"],
            ["SUM(A1:B2)"],
            ["SUM($A$1:$B$2)"],
            ["SUM($A1:B$2)"],
            ["Sheet2!A1"],
            ["Sheet2!$A$1"],
            ["Sheet2!$A1"],
            ["Sheet2!A$1"],
            ["SUM(Sheet2!A1:B2)"],
            ["SUM(Sheet2!$A$1:$B$2)"],
            ["SUM(Sheet2!$A1:B$2)"],
        ]
    );
}

#[test]
fn test_xlsb_formula_sheet_names() {
    // Test that sheet names in xlsb formulas are quoted when Excel quotes them.
    let mut excel: Xlsb<_> = wb("formula_sheet_names.xlsb");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["Plain!$A$1"],
            ["SUM(_under!$A$1:$A$2)"],
            ["Sales.2024!$A$1"],
            ["SUM(Ünicode!$A$1:$A$2)"],
            ["Rates!$A$1"],
            ["SUM('My Sheet'!$A$1:$A$2)"],
            ["'Bob''s'!$A$1"],
            ["SUM('a-b'!$A$1:$A$2)"],
            ["'€uro'!$A$1"],
            ["SUM('2024'!$A$1:$A$2)"],
            ["'A1'!$A$1"],
            ["SUM('XFD1'!$A$1:$A$2)"],
            ["XFE1!$A$1"],
            ["SUM('R'!$A$1:$A$2)"],
            ["'C'!$A$1"],
            ["SUM('RC'!$A$1:$A$2)"],
            ["'R2C3'!$A$1"],
            ["SUM('TRUE'!$A$1:$A$2)"],
            ["SALES!$A$1"],
            ["SUM('Q3 SALES'!$A$1:$A$2)"],
        ]
    );
}

#[test]
fn test_xlsb_formula_external_sheets() {
    // Test that references to sheets of other workbooks are read from xlsb
    // formulas, written as in xlsx with the number of the other workbook. The
    // second file is the first with an add-in link added before the other
    // workbooks, which must not change their numbers.
    for file in [
        "formula_external_sheets.xlsb",
        "formula_external_sheets_addin.xlsb",
    ] {
        let mut excel: Xlsb<_> = wb(file);
        let formulas = excel.worksheet_formula("Sheet1").unwrap();
        range_eq!(
            formulas,
            [
                ["[1]Data!$A$1"],
                ["SUM([1]Second!$A$1:$A$2)"],
                ["[2]Data!$A$1"],
                ["Sheet2!$A$1"],
                ["'[1]My Sheet'!$A$1"],
            ],
            format!(" in {file}")
        );
    }
}

#[test]
fn test_xlsb_formula_shared_formulas() {
    // Test that formulas filled down a column are read from an xlsb file with
    // their references adjusted for each cell, and match the xlsx file saved
    // from the same workbook.
    // See pull request #712.
    let mut xlsb: Xlsb<_> = wb("shared_formulas.xlsb");
    let mut xlsx: Xlsx<_> = wb("shared_formulas.xlsx");

    for sheet in ["Sheet1", "Data"] {
        let formulas = xlsb.worksheet_formula(sheet).unwrap();
        let expected = xlsx.worksheet_formula(sheet).unwrap();
        for (row, col, formula) in expected.used_cells() {
            let pos = (row as u32, col as u32);
            assert_eq!(formulas.get_value(pos), Some(formula), "{sheet} {pos:?}");
        }
    }

    let formulas = xlsb.worksheet_formula("Sheet1").unwrap();
    assert_eq!(formulas.used_cells().count(), 1202);

    let formula_at = |pos| formulas.get_value(pos).map(std::string::String::as_str);
    assert_eq!(formula_at((0, 1)), Some("$A1*C$1+A1")); // B1.
    assert_eq!(formula_at((199, 1)), Some("$A200*C$1+A200")); // B200.
    assert_eq!(
        formula_at((199, 3)),
        Some("IF(A200>=100,A200>B200,A200<=C$1)") // D200.
    );
    assert_eq!(
        formula_at((199, 4)),
        Some("Data!B200+SUM(Data!$A$4:B200)") // E200.
    );
    assert_eq!(formula_at((199, 6)), Some("A199-$A$1")); // G200.
}

#[test]
fn test_xlsb_formula_values() {
    // Test that the cached values of formula cells are read from an xlsb file.
    let mut excel: Xlsb<_> = wb("formula_values.xlsb");
    let range = excel.worksheet_range("formula_vals").unwrap();
    range_eq!(
        range,
        [[Float(3.)], [String("Ab".to_string())], [Bool(false)]]
    );
}

#[test]
fn test_xlsb_formula_error_values() {
    // Test that formula cells whose cached value is an error are read from an
    // xlsb file. See issue #716.
    let mut excel: Xlsb<_> = wb("formula_error_values.xlsb");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("=NA()".to_string()), Error(NA)],
            [String("=1/0".to_string()), Error(Div0)],
            [String("=\"a\"+1".to_string()), Error(Value)],
            [String("=SQRT(-1)".to_string()), Error(Num)],
            [String("=INDEX(A1:A2,3)".to_string()), Error(Ref)],
            [String("=NOSUCHFUNC()".to_string()), Error(Name)],
            [
                String("=VLOOKUP(\"x\",A1:A6,1,FALSE)".to_string()),
                Error(NA)
            ],
        ]
    );
}

#[test]
fn test_xlsb_float_values() {
    // Test that float values are read from an xlsb file.
    let mut excel: Xlsb<_> = wb("float_values.xlsb");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [Float(1.23)],
            [Float(12.34)],
            [Float(123.45)],
            [Float(1234.56)],
            [Float(12345.67)],
        ]
    );
}

#[test]
fn test_xlsb_short_cell_records() {
    // Test that cells stored as short records, which have no column and follow
    // the previous cell in the row, are read from an xlsb file.
    let mut excel: Xlsb<_> = wb("short_cell_records.xlsb");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [
                String("Name".to_string()),
                String("Value".to_string()),
                String("Flag".to_string())
            ],
            [String("a".to_string()), Float(1.5), Bool(true)],
            [String("b".to_string()), Int(2), Bool(false)],
        ]
    );
}

#[test]
fn test_xls_formula() {
    // Test that worksheet formulas are read from every sheet of an xls file,
    // along with the VBA project references and module names.
    let mut excel: Xls<_> = wb("issues.xls");
    let sheets = excel.sheet_names().to_owned();
    for s in sheets {
        let _ = excel.worksheet_formula(&s).unwrap();
    }

    let formula = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formula, [["B1+OneRange".to_string()]]);
    let vba = excel.vba_project().unwrap().unwrap();
    let references = vba.get_references();
    assert_eq!(
        references,
        [
            Reference {
                name: "stdole".to_string(),
                description: "OLE Automation".to_string(),
                path: "C:\\Windows\\SysWOW64\\stdole2.tlb".into(),
            },
            Reference {
                name: "Office".to_string(),
                description: "Microsoft Office 16.0 Object Library".to_string(),
                path: "C:\\Program Files (x86)\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL"
                    .into(),
            },
        ]
    );
    assert_eq!(
        vba.get_module_names(),
        [
            "Sheet1",
            "Sheet2",
            "Sheet3",
            "Sheet4",
            "ThisWorkbook",
            "testVBA",
        ]
    );
}

#[test]
fn test_ods_formula() {
    // Test that worksheet formulas are read from every sheet of an ods file.
    let mut excel: Ods<_> = wb("issues.ods");
    for s in excel.sheet_names() {
        let _ = excel.worksheet_formula(&s).unwrap();
    }
    let formula = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formula, [["of:=[.B1]+$$OneRange".to_string()]]);
}

#[test]
fn test_xlsx_empty_sheet() {
    // Test that an empty sheet returns an empty range with no start or end.
    let mut excel: Xlsx<_> = wb("empty_sheet.xlsx");
    for s in excel.sheet_names() {
        let range = excel.worksheet_range(&s).unwrap();
        assert_eq!(range.start(), None, "wrong start");
        assert_eq!(range.end(), None, "wrong end");
        assert_eq!(range.get_size(), (0, 0), "wrong size");
    }
}

#[test]
fn test_xlsx_get_value_past_end() {
    // Test that get_value() returns None for a position past the end of the
    // range. See issue #120.
    let mut excel: Xlsx<_> = wb("issues.xlsx");

    let range = excel.worksheet_range("issue2").unwrap();
    let end = range.end().unwrap();

    let a = range.get_value((0, end.1 + 1));
    assert_eq!(None, a);

    let b = range.get_value((0, 0));
    assert_eq!(Some(&Float(1.)), b);
}

#[test]
fn test_all_sheet_names_order() {
    // Test that sheet_names() preserves the sheet order of the file in every
    // format. See issue #127.
    let ordered_names: Vec<_> = [
        "Sheet1", "Sheet2", "Sheet3", "Sheet4", "Sheet5", "Sheet6", "Sheet7", "Sheet8",
    ]
    .iter()
    .map(|&s| s.to_string())
    .collect();

    for ext in &["ods", "xls", "xlsx", "xlsb"] {
        let p = test_path(&format!("sheet_names_order.{ext}"));
        let workbook = open_workbook_auto(&p).expect(&p);
        assert_eq!(
            workbook.sheet_names(),
            &ordered_names[..],
            "{ext} sheets should be ordered"
        );
    }
}

#[test]
fn test_xls_mul_rk() {
    // Test that values stored in MULRK records are read from an xls file.
    let mut xls: Xls<_> = wb("adhocallbabynames1996to2016.xls");
    let range = xls.worksheet_range("Boys").unwrap();
    assert_eq!(range.get_value((6, 2)), Some(&Float(9.)));
}

#[test]
fn test_xls_mul_rk_inverted_columns() {
    // Test that a MulRk record whose colLast is below colFirst returns a length
    // error instead of panicking with arithmetic overflow. See issue #847.
    let path = test_path("mulrk_inverted_columns.xls");
    assert!(matches!(
        open_workbook::<Xls<_>, _>(&path),
        Err(XlsError::Len {
            typ: "MulRk column",
            expected: 5,
            found: 2,
        })
    ));
    assert!(open_workbook_auto(&path).is_err());
}

#[test]
fn test_xls_mul_rk_column_count_overflow() {
    // Test that a MulRk record with colFirst = 0 and colLast = u16::MAX returns
    // a length error instead of overflowing u16 addition. See issue #847.
    let path = test_path("mulrk_column_count_overflow.xls");
    assert!(matches!(
        open_workbook::<Xls<_>, _>(&path),
        Err(XlsError::Len {
            typ: "rk",
            expected: 393_222,
            found: 6,
        })
    ));
    assert!(open_workbook_auto(&path).is_err());
}

#[test]
fn test_xlsx_skip_phonetic_text() {
    // Test that phonetic (furigana) runs in a shared string are skipped.
    let mut xls: Xlsx<_> = wb("rph.xlsx");
    let range = xls.worksheet_range("Sheet1").unwrap();
    assert_eq!(
        range.get_value((0, 0)),
        Some(&String("課きく　毛こ".to_string()))
    );
}

#[test]
fn test_xlsx_worksheet_range_does_not_overflow() {
    // Test that reading the first worksheet range does not overflow.
    // See issue #174.
    let mut xls: Xlsx<_> = wb("worksheet_range_does_not_overflow.xlsx");
    xls.worksheet_range_at(0).unwrap().unwrap();
}

#[test]
fn test_xlsx_tables() {
    // Test that tables are loaded and read by name, including conversion to an
    // owned Range.
    let mut xls: Xlsx<_> = wb("temperature-table.xlsx");
    xls.load_tables().unwrap();
    let table_names = xls.table_names();
    assert_eq!(table_names[0], "Temperature");
    assert_eq!(table_names[1], "OtherTable");
    let table = xls
        .table_by_name("Temperature")
        .expect("Parsing table's sheet should not error");
    assert_eq!(table.name(), "Temperature");
    assert_eq!(table.columns()[0], "label");
    assert_eq!(table.columns()[1], "value");
    let data = table.data();
    assert_eq!(data.get((0, 0)), Some(&String("celsius".to_owned())));
    assert_eq!(data.get((1, 0)), Some(&String("fahrenheit".to_owned())));
    assert_eq!(data.get((0, 1)), Some(&Float(22.2222)));
    assert_eq!(data.get((1, 1)), Some(&Float(72.0)));
    // Check the second table
    let table = xls
        .table_by_name("OtherTable")
        .expect("Parsing table's sheet should not error");
    assert_eq!(table.name(), "OtherTable");
    assert_eq!(table.columns()[0], "label2");
    assert_eq!(table.columns()[1], "value2");
    let data = table.data();
    assert_eq!(data.get((0, 0)), Some(&String("something".to_owned())));
    assert_eq!(data.get((1, 0)), Some(&String("else".to_owned())));
    assert_eq!(data.get((0, 1)), Some(&Float(12.5)));
    assert_eq!(data.get((1, 1)), Some(&Float(64.0)));
    xls.worksheet_range_at(0).unwrap().unwrap();

    // Check if owned data works
    let owned_data: Range<Data> = table.into();

    assert_eq!(
        owned_data.get((0, 0)),
        Some(&String("something".to_owned()))
    );
    assert_eq!(owned_data.get((1, 0)), Some(&String("else".to_owned())));
    assert_eq!(owned_data.get((0, 1)), Some(&Float(12.5)));
    assert_eq!(owned_data.get((1, 1)), Some(&Float(64.0)));
}

#[test]
fn test_xlsx_tables_by_ref() {
    // Test that tables are read by reference with DataRef values, including
    // conversion to an owned Range.
    let mut xls: Xlsx<_> = wb("temperature-table.xlsx");
    xls.load_tables().unwrap();
    let table_names = xls.table_names();
    assert_eq!(table_names[0], "Temperature");
    assert_eq!(table_names[1], "OtherTable");
    let table = xls
        .table_by_name_ref("Temperature")
        .expect("Parsing table's sheet should not error");
    assert_eq!(table.name(), "Temperature");
    assert_eq!(table.columns()[0], "label");
    assert_eq!(table.columns()[1], "value");
    let data = table.data();
    assert_eq!(
        data.get((0, 0))
            .expect("Could not get data from table ref."),
        &DataRef::SharedString("celsius")
    );
    assert_eq!(
        data.get((1, 0))
            .expect("Could not get data from table ref."),
        &DataRef::SharedString("fahrenheit")
    );
    assert_eq!(
        data.get((0, 1))
            .expect("Could not get data from table ref."),
        &DataRef::Float(22.2222)
    );
    assert_eq!(
        data.get((1, 1))
            .expect("Could not get data from table ref."),
        &DataRef::Float(72.0)
    );
    // Check the second table
    let table = xls
        .table_by_name_ref("OtherTable")
        .expect("Parsing table's sheet should not error");
    assert_eq!(table.name(), "OtherTable");
    assert_eq!(table.columns()[0], "label2");
    assert_eq!(table.columns()[1], "value2");
    let data = table.data();
    assert_eq!(
        data.get((0, 0))
            .expect("Could not get data from table ref."),
        &DataRef::SharedString("something")
    );
    assert_eq!(
        data.get((1, 0))
            .expect("Could not get data from table ref."),
        &DataRef::SharedString("else")
    );
    assert_eq!(
        data.get((0, 1))
            .expect("Could not get data from table ref."),
        &DataRef::Float(12.5)
    );
    assert_eq!(
        data.get((1, 1))
            .expect("Could not get data from table ref."),
        &DataRef::Float(64.0)
    );

    // Check if owned data works
    let owned_data: Range<DataRef> = table.into();

    assert_eq!(
        owned_data
            .get((0, 0))
            .expect("Could not get data from table ref."),
        &DataRef::SharedString("something")
    );
    assert_eq!(
        owned_data
            .get((1, 0))
            .expect("Could not get data from table ref."),
        &DataRef::SharedString("else")
    );
    assert_eq!(
        owned_data
            .get((0, 1))
            .expect("Could not get data from table ref."),
        &DataRef::Float(12.5)
    );
    assert_eq!(
        owned_data
            .get((1, 1))
            .expect("Could not get data from table ref."),
        &DataRef::Float(64.0)
    );
}

#[test]
fn test_xls_date() {
    // Test that dates and durations are read from an xls file with the 1900
    // epoch.
    let mut xls: Xls<_> = wb("date.xls");
    assert!(!xls.has_1904_epoch());
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false
        )))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTime(ExcelDateTime::new(
            10.632060185185185,
            ExcelDateTimeType::TimeDelta,
            false
        )))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let duration = chrono::Duration::seconds(255 * 60 * 60 + 10 * 60 + 10);
        assert_eq!(
            range.get_value((2, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_xls_date_1904() {
    // Test that dates and durations are read from an xls file with the 1904
    // epoch.
    let mut xls: Xls<_> = wb("date_1904.xls");
    assert!(xls.has_1904_epoch());
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            42735.0,
            ExcelDateTimeType::DateTime,
            true
        )))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTime(ExcelDateTime::new(
            10.632060185185185,
            ExcelDateTimeType::TimeDelta,
            true
        )))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let duration = chrono::Duration::seconds(255 * 60 * 60 + 10 * 60 + 10);
        assert_eq!(
            range.get_value((2, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_xlsx_date() {
    // Test that dates and durations are read from an xlsx file with the 1900
    // epoch.
    let mut xls: Xlsx<_> = wb("date.xlsx");
    assert!(!xls.has_1904_epoch());
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false
        )))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTime(ExcelDateTime::new(
            10.6320601851852,
            ExcelDateTimeType::TimeDelta,
            false
        )))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let duration = chrono::Duration::seconds(255 * 60 * 60 + 10 * 60 + 10);
        assert_eq!(
            range.get_value((2, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_all_date_east_asian_builtin_formats() {
    // Test that the East Asian built-in date formats are recognised. The first
    // 19 rows use built-in formats 27-36 and 50-58 without explicit
    // definitions. Each row contains 45306, 0.5, and 45306.123456789. The xls
    // fixture includes integer RK and floating NUMBER records.
    for (test_file, general_value) in [
        ("date_east_asian.xlsx", Float(45306.0)),
        ("date_east_asian.xls", Int(45306)),
    ] {
        let mut workbook = open_workbook_auto(test_path(test_file)).unwrap();
        let range = workbook.worksheet_range_at(0).unwrap().unwrap();
        let serial_values = [45306.0, 0.5, 45306.123456789];

        for (row, format_id) in (27..=36).chain(50..=58).enumerate() {
            for (column, value) in serial_values.iter().enumerate() {
                let expected = DateTime(ExcelDateTime::new(
                    *value,
                    ExcelDateTimeType::DateTime,
                    false,
                ));
                assert_eq!(
                    range.get_value((row as u32, column as u32)),
                    Some(&expected),
                    "{test_file}: built-in format {format_id}, column {column}"
                );
            }
        }

        // General and a custom numeric format must preserve ordinary numbers.
        for row in [19, 27] {
            assert_eq!(
                range.get_value((row, 0)),
                Some(&general_value),
                "{test_file}: row {row}"
            );
            assert_eq!(
                range.get_value((row, 1)),
                Some(&Float(0.5)),
                "{test_file}: row {row}"
            );
            assert_eq!(
                range.get_value((row, 2)),
                Some(&Float(45306.123456789)),
                "{test_file}: row {row}"
            );
        }

        // Standard formats 14/20/22, Chinese custom dates, and custom clock time
        // all use the existing DateTime category. Format 46 and [h]:mm:ss are durations.
        for (row, datetime_type) in [
            (20, ExcelDateTimeType::DateTime),  // Built-in 14: date.
            (21, ExcelDateTimeType::DateTime),  // Built-in 20: clock time.
            (22, ExcelDateTimeType::DateTime),  // Built-in 22: date and time.
            (23, ExcelDateTimeType::TimeDelta), // Built-in 46: elapsed time.
            (24, ExcelDateTimeType::DateTime),  // Chinese custom date.
            (25, ExcelDateTimeType::TimeDelta), // Custom [h]:mm:ss.
            (26, ExcelDateTimeType::DateTime),  // Custom hh:mm:ss.
        ] {
            for (column, value) in serial_values.iter().enumerate() {
                let expected = DateTime(ExcelDateTime::new(*value, datetime_type, false));
                assert_eq!(
                    range.get_value((row, column as u32)),
                    Some(&expected),
                    "{test_file}: control row {row}, column {column}"
                );
            }
        }
    }
}

#[test]
fn test_xlsx_date_east_asian_explicit_formats() {
    // Test that an explicit format definition takes precedence over the East
    // Asian built-in format with the same id.
    let mut workbook: Xlsx<_> = wb("date_east_asian_explicit.xlsx");
    let range = workbook.worksheet_range_at(0).unwrap().unwrap();

    for (column, value) in [45306.0, 0.5, 45306.123456789].iter().enumerate() {
        // Explicit General on ID 27 and numeric format on ID 14 take precedence.
        for row in [0, 1] {
            assert_eq!(range.get_value((row, column as u32)), Some(&Float(*value)));
        }
        // Explicit date on ID 0 and clock time on ID 32 also take precedence.
        let expected = DateTime(ExcelDateTime::new(
            *value,
            ExcelDateTimeType::DateTime,
            false,
        ));
        for row in [2, 3] {
            assert_eq!(range.get_value((row, column as u32)), Some(&expected));
        }
    }
}

#[test]
fn test_xls_format_id_overrides_builtin() {
    // Test that a Format record with an id outside the ranges allowed by the
    // specification takes precedence over the built-in date format with the
    // same id. The file defines format 50 as `0.000` and format 51 as `0.0`.
    // See issue #798.
    let mut workbook: Xls<_> = wb("format_id_overrides_builtin.xls");
    let range = workbook.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(range.get_value((1, 1)), Some(&Float(3.505)));
    assert_eq!(range.get_value((2, 1)), Some(&Float(286.5)));
    assert_eq!(range.get_value((3, 1)), Some(&Int(5)));
}

// Test that a custom number format whose `formatCode` contains quoted literal
// text (e.g. `mmmm" "yyyy`) is detected as a date. The quotes are stored in
// styles.xml as `&quot;` XML entity references, so the format detection must
// see the unescaped string. Otherwise the `;` inside `&quot;` causes
// `detect_custom_number_format` to bail out early and the cell is reported as a
// plain `Float`. All four cells use the same serial value (2021-01-01) but
// different quoted custom formats covering English month names, ISO-like dates
// with quoted separators, a locale-prefixed English long-date format, and a
// Japanese era format.
#[test]
fn test_xlsx_date_custom_format_with_quoted_text() {
    let mut xls: Xlsx<_> = wb("date_quoted_format.xlsx");
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    let expected = DateTime(ExcelDateTime::new(
        44197.0,
        ExcelDateTimeType::DateTime,
        false,
    ));

    // A1: `mmmm" "yyyy`
    assert_eq!(range.get_value((0, 0)), Some(&expected));
    // A2: `yyyy"-"mm"-"dd`
    assert_eq!(range.get_value((1, 0)), Some(&expected));
    // A3: `[$-409]mmmm" "d", "yyyy`
    assert_eq!(range.get_value((2, 0)), Some(&expected));
    // A4: `[$-411]ggge"年"m"月"d"日";@` (Japanese era)
    assert_eq!(range.get_value((3, 0)), Some(&expected));
}

#[test]
fn test_xlsx_date_custom_format_with_quoted_escape_chars() {
    // Test that `_`, `\` and `*` inside quoted text in a custom number format
    // are read as literals and don't consume the closing quote, which would
    // invert the quoting of the rest of the format. See pull request #828.
    let mut xlsx: Xlsx<_> = wb("date_quoted_escape_chars.xlsx");
    let range = xlsx.worksheet_range_at(0).unwrap().unwrap();

    let date = DateTime(ExcelDateTime::new(
        40801.0,
        ExcelDateTimeType::DateTime,
        false,
    ));

    // A1: `"SKU_"000" pcs"`
    assert_eq!(range.get_value((0, 0)), Some(&Float(42.0)));

    // A2: `0.0"*"" ms"`
    assert_eq!(range.get_value((1, 0)), Some(&Float(1.5)));

    // A3: `"*"yyyy\-mm\-dd`
    assert_eq!(range.get_value((2, 0)), Some(&date));

    // A4: `"C:\"yyyy\-mm\-dd`
    assert_eq!(range.get_value((3, 0)), Some(&date));
}

#[test]
fn test_xlsx_date_1904_extlst() {
    // Test that a 1904-system workbook whose extLst also contains an
    // <x15:workbookPr> extension element (which shares the "workbookPr" local
    // name but carries no date1904 attribute) is still read on the 1904 epoch.
    // See issue #706.
    let xlsx: Xlsx<_> = wb("date_1904_extlst.xlsx");
    assert!(xlsx.has_1904_epoch());
}

#[test]
fn test_xlsx_date_1904() {
    // Test that dates and durations are read from an xlsx file with the 1904
    // epoch.
    let mut xls: Xlsx<_> = wb("date_1904.xlsx");
    assert!(xls.has_1904_epoch());
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            42735.0,
            ExcelDateTimeType::DateTime,
            true
        )))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTime(ExcelDateTime::new(
            10.6320601851852,
            ExcelDateTimeType::TimeDelta,
            true
        )))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let duration = chrono::Duration::seconds(255 * 60 * 60 + 10 * 60 + 10);
        assert_eq!(
            range.get_value((2, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_xlsx_date_iso() {
    // Test that ISO 8601 date, time and datetime strings are read as
    // DateTimeIso and converted with chrono.
    let mut xls: Xlsx<_> = wb("date_iso.xlsx");
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTimeIso("2021-01-01".to_string()))
    );
    assert_eq!(
        range.get_value((1, 0)),
        Some(&DateTimeIso("2021-01-01T10:10:10".to_string()))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTimeIso("10:10:10".to_string()))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));
        assert_eq!(range.get_value((0, 0)).unwrap().as_time(), None);
        assert_eq!(range.get_value((0, 0)).unwrap().as_datetime(), None);

        let time = chrono::NaiveTime::from_hms_opt(10, 10, 10).unwrap();
        assert_eq!(range.get_value((2, 0)).unwrap().as_time(), Some(time));
        assert_eq!(range.get_value((2, 0)).unwrap().as_date(), None);
        assert_eq!(range.get_value((2, 0)).unwrap().as_datetime(), None);

        let datetime = chrono::NaiveDateTime::new(date, time);
        assert_eq!(
            range.get_value((1, 0)).unwrap().as_datetime(),
            Some(datetime)
        );
        assert_eq!(range.get_value((1, 0)).unwrap().as_time(), Some(time));
        assert_eq!(range.get_value((1, 0)).unwrap().as_date(), Some(date));
    }
}

#[test]
fn test_ods_date() {
    // Test that ods dates, datetimes and durations are read as ISO values and
    // converted with chrono.
    let mut ods: Ods<_> = wb("date.ods");
    let range = ods.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTimeIso("2021-01-01".to_string()))
    );
    assert_eq!(
        range.get_value((1, 0)),
        Some(&DateTimeIso("2021-01-01T10:10:10".to_string()))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DurationIso("PT10H10M10S".to_string()))
    );
    assert_eq!(
        range.get_value((3, 0)),
        Some(&DurationIso("PT10H10M10.123456S".to_string()))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let time = chrono::NaiveTime::from_hms_opt(10, 10, 10).unwrap();
        assert_eq!(range.get_value((2, 0)).unwrap().as_time(), Some(time));

        let datetime = chrono::NaiveDateTime::new(date, time);
        assert_eq!(
            range.get_value((1, 0)).unwrap().as_datetime(),
            Some(datetime)
        );

        let time = chrono::NaiveTime::from_hms_micro_opt(10, 10, 10, 123456).unwrap();
        assert_eq!(range.get_value((3, 0)).unwrap().as_time(), Some(time));

        let duration =
            chrono::Duration::microseconds((10 * 60 * 60 + 10 * 60 + 10) * 1_000_000 + 123456);
        assert_eq!(
            range.get_value((3, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_xlsb_date() {
    // Test that dates and durations are read from an xlsb file with the 1900
    // epoch.
    let mut xls: Xlsb<_> = wb("date.xlsb");
    assert!(!xls.has_1904_epoch());
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false
        )))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTime(ExcelDateTime::new(
            10.6320601851852,
            ExcelDateTimeType::TimeDelta,
            false
        )))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let duration = chrono::Duration::seconds(255 * 60 * 60 + 10 * 60 + 10);
        assert_eq!(
            range.get_value((2, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_xlsb_date_rk_int() {
    // Test that a date stored as an integer RK value is read as a date. The
    // fixture is date.xlsb with A1 (2021-01-01) and B1 stored as integer RK
    // values (44197 and 15) rather than float ones, as some writers (e.g.
    // Aspose.Cells) store whole numbers.
    let mut xls: Xlsb<_> = wb("date_rk_int.xlsb");
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false
        )))
    );
    // An integer without a date format is unchanged.
    assert_eq!(range.get_value((0, 1)), Some(&Int(15)));
}

#[test]
fn test_xlsb_font_name_like_record_type() {
    // Test that the body of an unmatched styles record isn't read as records.
    // The fixture is date.xlsb with the font renamed to "Ari\u{4E9}l", as the
    // UTF-16 bytes of U+04E9 are the same as a BrtBeginCellXFs record type.
    // See issue #885.
    let mut xls: Xlsb<_> = wb("font_name_like_record_type.xlsb");
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false
        )))
    );
}

#[test]
fn test_xlsb_date_1904() {
    // Test that dates and durations are read from an xlsb file with the 1904
    // epoch.
    let mut xls: Xlsb<_> = wb("date_1904.xlsb");
    assert!(xls.has_1904_epoch());
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            42735.0,
            ExcelDateTimeType::DateTime,
            true
        )))
    );
    assert_eq!(
        range.get_value((2, 0)),
        Some(&DateTime(ExcelDateTime::new(
            10.6320601851852,
            ExcelDateTimeType::TimeDelta,
            true
        )))
    );

    #[cfg(feature = "chrono")]
    {
        let date = chrono::NaiveDate::from_ymd_opt(2021, 1, 1).unwrap();
        assert_eq!(range.get_value((0, 0)).unwrap().as_date(), Some(date));

        let duration = chrono::Duration::seconds(255 * 60 * 60 + 10 * 60 + 10);
        assert_eq!(
            range.get_value((2, 0)).unwrap().as_duration(),
            Some(duration)
        );
    }
}

#[test]
fn test_xls_continued_extended_string() {
    // Test that an xls file that failed with "Continued record too short while
    // reading extended string" opens. See issue #219.
    let _: Xls<_> = wb("continued_extended_string.xls");
}

#[test]
fn test_xlsm_simple_range() {
    // Test that a simple range of strings is read from an xlsm file.
    // See issue #221.
    let mut excel: Xlsx<_> = wb("simple_range.xlsm");

    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("Cell_A1".to_string()), String("Cell_B1".to_string())],
            [String("Cell_A2".to_string()), String("Cell_B2".to_string())]
        ]
    );
}

#[test]
fn test_xlsx_invalid_relationship_errors() {
    // Test that a corrupted file with an invalid relationship returns an error
    // instead of panicking. See issue #252.
    let path = test_path("invalid_relationship_errors.xlsx");
    assert!(open_workbook::<Xlsx<_>, _>(path).is_err());
}

#[test]
fn test_xlsx_missing_r_attributes() {
    // Test that cells without an `r` attribute are read like the same file
    // fixed by Excel. See issue #261.
    let mut workbook_with_missing_r_attributes: Xlsx<_> = wb("missing_r_attributes.xlsx");
    let mut workbook_fixed_by_excel: Xlsx<_> = wb("missing_r_attributes_fixed_by_excel.xlsx");

    let range_a = workbook_fixed_by_excel
        .worksheet_range("Some Sheet")
        .unwrap();

    let range_b = workbook_with_missing_r_attributes
        .worksheet_range("Some Sheet")
        .unwrap();

    assert_eq!(range_a.cells().count(), 462);
    assert_eq!(range_a.cells().count(), 462);
    assert_eq!(range_a.rows().count(), 66);
    assert_eq!(range_b.rows().count(), 66);

    assert_eq!(
        range_b.get_value((0, 0)).unwrap(),
        &String("String Value 32".into())
    );
    range_b
        .rows()
        .nth(4)
        .unwrap()
        .iter()
        .for_each(|cell| assert!(cell.is_empty()));

    assert_eq!(range_b.get_value((60, 6)).unwrap(), &Float(939.));
    assert_eq!(
        range_b.get_value((65, 0)).unwrap(),
        &String("String Value 42".into())
    );

    assert_eq!(
        range_b.get_value((65, 3)).unwrap(),
        &String("String Value 8".into())
    );

    range_a
        .rows()
        .zip(range_b.rows().filter(|r| !r.is_empty()))
        .enumerate()
        .for_each(|(i, (lhs, rhs))| {
            assert_eq!(
                lhs,
                rhs,
                "Expected row {} to be {:?}, but found {:?}",
                i + 1,
                lhs,
                rhs
            )
        });
}

#[test]
fn test_xls_float_decimals() {
    // Test that a float with many decimal places is read exactly from an xls
    // file.
    let mut excel: Xls<_> = wb("xls_wrong_decimals.xls");
    let range = excel
        .worksheet_range_at(0)
        .unwrap()
        .unwrap()
        .range((0, 0), (0, 0));
    range_eq!(range, [[0.525625],]);
}

#[test]
fn test_xls_repeated_reads_are_consistent() -> Result<(), calamine::Error> {
    // Test that the same cell reads the same value on repeated opens.
    // See issue #271.
    let mut count = 0;
    let mut values = Vec::new();
    loop {
        let mut workbook: Xls<_> = wb("repeated_reads_are_consistent.xls");
        let v = workbook.worksheets();
        let (sheetname, range) = v.first().expect("bad format");
        assert_eq!(sheetname, "sheet1");
        let value = range.get((0, 1)).map(|s| s.to_string());
        values.push(value);
        count += 1;
        if count > 20 {
            break;
        }
    }

    values.sort_unstable();
    values.dedup();

    assert_eq!(&values, &[Some("yyy_name".to_string())]);

    Ok(())
}

#[test]
fn test_xlsx_merge_cells_by_sheet_name() {
    // Test that merged cells are read by sheet name.
    let mut excel: Xlsx<_> = wb("merge_cells.xlsx");
    let merge_cells = excel.merge_cells_by_sheet_name("Sheet1").unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (0, 1)),
            Dimensions::new((1, 0), (3, 0)),
            Dimensions::new((1, 1), (3, 3))
        ]
    );
}

#[test]
fn test_xlsx_merge_cells_by_sheet_id() {
    // Test that merged cells are read by sheet index.
    let mut excel: Xlsx<_> = wb("merge_cells.xlsx");
    let merge_cells = excel.merge_cells_by_sheet_id(0).unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (0, 1)),
            Dimensions::new((1, 0), (3, 0)),
            Dimensions::new((1, 1), (3, 3))
        ]
    );
}

#[test]
fn test_xlsb_merge_cells_by_sheet_name() {
    // Test that merged cells are read by sheet name.
    let mut excel: Xlsb<_> = wb("merge_cells.xlsb");
    let merge_cells = excel.merge_cells_by_sheet_name("Sheet1").unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (0, 1)),
            Dimensions::new((1, 0), (3, 0)),
            Dimensions::new((1, 1), (3, 3))
        ]
    );
}

#[test]
fn test_xlsb_merge_cells_by_sheet_id() {
    // Test that merged cells are read by sheet index.
    let mut excel: Xlsb<_> = wb("merge_cells.xlsb");
    let merge_cells = excel.merge_cells_by_sheet_id(0).unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (0, 1)),
            Dimensions::new((1, 0), (3, 0)),
            Dimensions::new((1, 1), (3, 3))
        ]
    );
}

#[test]
fn test_xlsb_merge_cells_none() {
    // Test that a sheet without merged cells returns an empty list.
    let mut excel: Xlsb<_> = wb("date.xlsb");
    assert!(excel.merge_cells_by_sheet_id(0).unwrap().is_empty());
}

#[test]
fn test_xlsb_merge_cells_not_found() {
    // Test that merged cells for an unknown sheet name or index return an error.
    let mut excel: Xlsb<_> = wb("merge_cells.xlsb");
    assert!(excel.merge_cells_by_sheet_name("NoSuchSheet").is_err());
    assert!(excel.merge_cells_by_sheet_id(99).is_err());
}

#[test]
fn test_xlsx_merge_cells_by_sheet_name_not_found() {
    // Test that merged cells for an unknown sheet name return an error.
    let mut excel: Xlsx<_> = wb("merge_cells.xlsx");
    assert!(excel.merge_cells_by_sheet_name("NoSuchSheet").is_err());
}

#[test]
fn test_xlsx_merge_cells_by_sheet_id_out_of_range() {
    // Test that merged cells for an out of range sheet index return an error.
    let mut excel: Xlsx<_> = wb("merge_cells.xlsx");
    assert!(excel.merge_cells_by_sheet_id(99).is_err());
}

#[test]
fn test_xlsx_merge_cells_all_sheets_by_name() {
    // Test that merged cells are read for every sheet by name.
    let mut excel: Xlsx<_> = wb("merged_range.xlsx");

    let merge_cells = excel.merge_cells_by_sheet_name("Sheet1").unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 7), (1, 7)), // H1:H2
            Dimensions::new((0, 0), (1, 0)), // A1:A2
            Dimensions::new((0, 1), (1, 1)), // B1:B2
            Dimensions::new((0, 2), (1, 3)), // C1:D2
            Dimensions::new((2, 2), (2, 3)), // C3:D3
            Dimensions::new((3, 2), (3, 3)), // C4:D4
            Dimensions::new((0, 4), (1, 4)), // E1:E2
            Dimensions::new((0, 5), (1, 5)), // F1:F2
            Dimensions::new((0, 6), (1, 6)), // G1:G2
        ]
    );

    let merge_cells = excel.merge_cells_by_sheet_name("Sheet2").unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (3, 0)), // A1:A4
            Dimensions::new((2, 2), (3, 3)), // C3:D4
            Dimensions::new((0, 5), (3, 7)), // F1:H4
            Dimensions::new((0, 1), (1, 1)), // B1:B2
            Dimensions::new((0, 2), (1, 3)), // C1:D2
            Dimensions::new((0, 4), (1, 4)), // E1:E2
        ]
    );
}

#[test]
fn test_xls_merge_cells_by_sheet_name() {
    // Test that merged cells are read by sheet name.
    let excel: Xls<_> = wb("merge_cells.xls");
    let merge_cells = excel.merge_cells_by_sheet_name("Sheet1").unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (0, 1)),
            Dimensions::new((1, 0), (3, 0)),
            Dimensions::new((1, 1), (3, 3))
        ]
    );
}

#[test]
fn test_xls_merge_cells_by_sheet_id() {
    // Test that merged cells are read by sheet index.
    let excel: Xls<_> = wb("merge_cells.xls");
    let merge_cells = excel.merge_cells_by_sheet_id(0).unwrap();

    assert_eq!(
        merge_cells,
        [
            Dimensions::new((0, 0), (0, 1)),
            Dimensions::new((1, 0), (3, 0)),
            Dimensions::new((1, 1), (3, 3))
        ]
    );
}

#[test]
fn test_xls_merge_cells_by_sheet_name_not_found() {
    // Test that merged cells for an unknown sheet name return an error.
    let excel: Xls<_> = wb("merge_cells.xls");
    assert!(excel.merge_cells_by_sheet_name("NoSuchSheet").is_err());
}

#[test]
fn test_xls_merge_cells_by_sheet_id_out_of_range() {
    // Test that merged cells for an out of range sheet index return an error.
    let excel: Xls<_> = wb("merge_cells.xls");
    assert!(excel.merge_cells_by_sheet_id(99).is_err());
}

#[cfg(feature = "picture")]
fn digest(data: &[u8]) -> [u8; 32] {
    use sha2::digest::Digest;
    let mut hasher = sha2::Sha256::new();
    hasher.update(data);
    hasher.finalize().into()
}

// Test that embedded pictures are extracted from every format and match the
// source images. Requires the picture feature: cargo test --features picture.
#[test]
#[cfg(feature = "picture")]
fn test_all_pictures() -> Result<(), calamine::Error> {
    let jpg_path = test_path("picture.jpg");
    let png_path = test_path("picture.png");

    let xlsx_path = "picture.xlsx";
    let xlsb_path = "picture.xlsb";
    let xls_path = "picture.xls";
    let ods_path = "picture.ods";

    let jpg_hash = digest(&std::fs::read(jpg_path)?);
    let png_hash = digest(&std::fs::read(png_path)?);

    let xlsx: Xlsx<_> = wb(xlsx_path);
    let xlsb: Xlsb<_> = wb(xlsb_path);
    let xls: Xls<_> = wb(xls_path);
    let ods: Ods<_> = wb(ods_path);

    let mut pictures = Vec::with_capacity(8);
    let mut pass = 0;

    if let Some(pics) = xlsx.pictures() {
        pictures.extend(pics);
    }
    if let Some(pics) = xlsb.pictures() {
        pictures.extend(pics);
    }
    if let Some(pics) = xls.pictures() {
        pictures.extend(pics);
    }
    if let Some(pics) = ods.pictures() {
        pictures.extend(pics);
    }
    for (ext, data) in pictures {
        let pic_hash = digest(&data);
        if ext == "jpg" || ext == "jpeg" {
            assert_eq!(jpg_hash, pic_hash);
        } else if ext == "png" {
            assert_eq!(png_hash, pic_hash);
        }
        pass += 1;
    }
    assert_eq!(pass, 8);

    Ok(())
}

// Test that picture positions are extracted from DrawingML anchors.
#[test]
#[cfg(feature = "picture")]
fn test_xlsx_pictures_with_positions_drawingml() -> Result<(), calamine::Error> {
    let workbook: Xlsx<_> = wb("picture.xlsx");
    let pics = workbook.pictures_with_metadata();

    assert_eq!(pics.len(), 2);

    let sheet1_pic = pics
        .iter()
        .find(|p| p.sheet_name == "Sheet1")
        .expect("no picture found for Sheet1");
    assert_eq!(sheet1_pic.extension, "jpg");
    assert_eq!(sheet1_pic.row, 0);
    assert_eq!(sheet1_pic.col, 0);
    assert!(!sheet1_pic.name.is_empty());

    let sheet2_pic = pics
        .iter()
        .find(|p| p.sheet_name == "Sheet2")
        .expect("no picture found for Sheet2");
    assert_eq!(sheet2_pic.extension, "png");
    assert_eq!(sheet2_pic.row, 0);
    assert_eq!(sheet2_pic.col, 0);

    Ok(())
}

// Test that picture positions are extracted from Excel 365 embedded style
// images.
#[test]
#[cfg(feature = "picture")]
fn test_xlsx_pictures_with_positions_richdata() -> Result<(), calamine::Error> {
    let workbook: Xlsx<_> = wb("picture_richdata.xlsx");
    let pics = workbook.pictures_with_metadata();

    assert_eq!(pics.len(), 1);
    assert_eq!(pics[0].extension, "png");
    assert_eq!(pics[0].sheet_name, "Sheet1");
    assert_eq!(pics[0].row, 1);
    assert_eq!(pics[0].col, 1);

    Ok(())
}

// Test that picture positions are read from a file with both in-cell (rich
// data) and over-cell (DrawingML) images on the same sheet.
#[test]
#[cfg(feature = "picture")]
fn test_xlsx_pictures_with_positions_mixed() -> Result<(), calamine::Error> {
    let workbook: Xlsx<_> = wb("pictures_in_cell_and_over_cell.xlsx");
    let mut pics = workbook.pictures_with_metadata();

    assert_eq!(pics.len(), 3);

    // Sort for a stable assertion order: by (row, col).
    pics.sort_by_key(|p| (p.row, p.col));

    // image1.png — in-cell at A1 (row 0, col 0).
    assert_eq!(pics[0].extension, "png");
    assert_eq!(pics[0].sheet_name, "Sheet1");
    assert_eq!(pics[0].row, 0);
    assert_eq!(pics[0].col, 0);

    // image2.png — in-cell at A3 (row 2, col 0).
    assert_eq!(pics[1].extension, "png");
    assert_eq!(pics[1].sheet_name, "Sheet1");
    assert_eq!(pics[1].row, 2);
    assert_eq!(pics[1].col, 0);

    // image3.png — over-cell DrawingML anchor at E9 (row 8, col 4).
    assert_eq!(pics[2].extension, "png");
    assert_eq!(pics[2].sheet_name, "Sheet1");
    assert_eq!(pics[2].row, 8);
    assert_eq!(pics[2].col, 4);

    Ok(())
}

#[test]
fn test_ods_merged_cells() {
    // Test that merged cells in an ods file are read with the value repeated
    // over the merged area.
    let mut ods: Ods<_> = wb("merged_cells.ods");
    let range = ods.worksheet_range_at(0).unwrap().unwrap();

    range_eq!(
        range,
        [
            [
                String("A".to_string()),
                String("B".to_string()),
                String("C".to_string())
            ],
            [
                String("A".to_string()),
                String("B".to_string()),
                String("C".to_string())
            ],
            [Empty, Empty, String("C".to_string())],
        ]
    );
}

#[test]
fn test_ods_number_rows_repeated() {
    // Test that number-rows-repeated attributes expand to the right rows,
    // including leading empty rows, for ranges and sub-ranges.
    let mut ods: Ods<_> = wb("number_rows_repeated.ods");
    let test_cropped_range = [
        [String("A".to_string()), String("B".to_string())],
        [String("C".to_string()), String("D".to_string())],
        [String("C".to_string()), String("D".to_string())],
        [Empty, Empty],
        [Empty, Empty],
        [String("C".to_string()), String("D".to_string())],
        [Empty, Empty],
        [String("C".to_string()), String("D".to_string())],
    ];

    let range = ods.worksheet_range_at(0).unwrap().unwrap();
    range_eq!(range, test_cropped_range);

    let range = range.range((0, 0), range.end().unwrap());
    range_eq!(
        range,
        [
            [String("A".to_string()), String("B".to_string())],
            [String("C".to_string()), String("D".to_string())],
            [String("C".to_string()), String("D".to_string())],
            [Empty, Empty],
            [Empty, Empty],
            [String("C".to_string()), String("D".to_string())],
            [Empty, Empty],
            [String("C".to_string()), String("D".to_string())],
        ]
    );

    let range = ods.worksheet_range_at(1).unwrap().unwrap();
    range_eq!(range, test_cropped_range);

    let range = range.range((0, 0), range.end().unwrap());
    range_eq!(
        range,
        [
            [Empty, Empty],
            [String("A".to_string()), String("B".to_string())],
            [String("C".to_string()), String("D".to_string())],
            [String("C".to_string()), String("D".to_string())],
            [Empty, Empty],
            [Empty, Empty],
            [String("C".to_string()), String("D".to_string())],
            [Empty, Empty],
            [String("C".to_string()), String("D".to_string())],
        ]
    );

    let range = ods.worksheet_range_at(2).unwrap().unwrap();
    range_eq!(range, test_cropped_range);

    let range = range.range((0, 0), range.end().unwrap());

    range_eq!(
        range,
        [
            [Empty, Empty],
            [Empty, Empty],
            [String("A".to_string()), String("B".to_string())],
            [String("C".to_string()), String("D".to_string())],
            [String("C".to_string()), String("D".to_string())],
            [Empty, Empty],
            [Empty, Empty],
            [String("C".to_string()), String("D".to_string())],
            [Empty, Empty],
            [String("C".to_string()), String("D".to_string())],
        ]
    );
}

#[test]
fn test_xls_formula_sheet_references() {
    // Test that formulas referencing other sheets are read correctly.
    // See issue #304.
    let mut wb: Xls<_> = wb("xls_formula.xls");
    let formula = wb.worksheet_formula("Sheet1").unwrap();
    let mut rows = formula.rows();
    assert_eq!(rows.next(), Some(&["A1*2".to_owned()][..]));
    assert_eq!(rows.next(), Some(&["2*Sheet2!A1".to_owned()][..]));
    assert_eq!(rows.next(), Some(&["A1+Sheet2!A1".to_owned()][..]));
    assert_eq!(rows.next(), None);
}

#[test]
fn test_xls_formula_external_sheets() {
    // Test that a reference to a sheet of another workbook isn't read as the
    // sheet of this workbook with the same index.
    let mut excel: Xls<_> = wb("formula_external_sheets.xls");
    let formulas = excel.worksheet_formula("Report").unwrap();
    let formulas = formulas.rows().map(|row| &*row[0]).collect::<Vec<_>>();
    assert_eq!(
        formulas,
        [
            "Data!A1",
            "'[1]Q1'!A1",
            "'[1]Q2 2024'!$A$1",
            "SUM('[1]Q2 2024'!$A$1:$A$3)",
            // The add-in between the two workbooks isn't numbered.
            "[2]USD!A1+'[1]Q1'!B2",
            // A deleted sheet.
            "#REF!A1",
        ]
    );
    assert_eq!(
        excel.defined_names(),
        [("Prices".to_string(), "'[1]Q2 2024'!$A$1:$A$3".to_string())]
    );
}

#[test]
fn test_xls_formula_references() {
    // Test that relative, absolute and mixed cell and area references, on the
    // same sheet and on another sheet, are read from xls formulas.
    let mut excel: Xls<_> = wb("formula_references.xls");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["A1"],
            ["$A$1"],
            ["$A1"],
            ["A$1"],
            ["SUM(A1:B2)"],
            ["SUM($A$1:$B$2)"],
            ["SUM($A1:B$2)"],
            ["Sheet2!A1"],
            ["Sheet2!$A$1"],
            ["Sheet2!$A1"],
            ["Sheet2!A$1"],
            ["Sheet2!B2"],
            ["Sheet2!$B2"],
            ["SUM(Sheet2!A1:B2)"],
            ["SUM(Sheet2!$A$1:$B$2)"],
            ["SUM(Sheet2!$A1:B$2)"],
        ]
    );
}

#[test]
fn test_xls_formula_ptg_mem_tokens() {
    // Test that formulas with a reference subexpression behind a PtgMemFunc
    // token, such as intersections and unions, are read from xls formulas. The
    // file was written by LibreOffice.
    let mut excel: Xls<_> = wb("formula_ptg_mem.xls");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [["A1:C3 B1:B3"], ["SUM((A1,B2))"], ["SUM(A1:A3 A2:C2)"],]
    );
}

#[test]
fn test_xls_formula_function_arguments() {
    // Test that xls formulas with MMULT() and LENB(), which are stored without
    // their number of arguments, are read.
    let mut excel: Xls<_> = wb("formula_function_arguments.xls");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["A1+A2"],
            ["A2*3"],
            ["LENB(\"abc\")"],
            ["SUM(MMULT(A1:B2,A1:B2))"],
            ["A1*2"],
        ]
    );
}

#[test]
fn test_xls_formula_sheet_names() {
    // Test that sheet names in xls formulas are quoted when Excel quotes them.
    let mut excel: Xls<_> = wb("formula_sheet_names.xls");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(
        formulas,
        [
            ["Plain!$A$1"],
            ["SUM(_under!$A$1:$A$2)"],
            ["Sales.2024!$A$1"],
            ["SUM(Ünicode!$A$1:$A$2)"],
            ["Rates!$A$1"],
            ["SUM('My Sheet'!$A$1:$A$2)"],
            ["'Bob''s'!$A$1"],
            ["SUM('a-b'!$A$1:$A$2)"],
            ["'€uro'!$A$1"],
            ["SUM('2024'!$A$1:$A$2)"],
            ["'A1'!$A$1"],
            ["SUM('XFD1'!$A$1:$A$2)"],
            ["XFE1!$A$1"],
            ["SUM('R'!$A$1:$A$2)"],
            ["'C'!$A$1"],
            ["SUM('RC'!$A$1:$A$2)"],
            ["'R2C3'!$A$1"],
            ["SUM('TRUE'!$A$1:$A$2)"],
            ["SALES!$A$1"],
            ["SUM('Q3 SALES'!$A$1:$A$2)"],
        ]
    );
}

#[test]
fn test_xls_formula_long_strings() {
    // Test that text results of formulas that are too long for one String
    // record are read in full.
    let mut excel: Xls<_> = wb("formula_long_strings.xls");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("0123456789".repeat(1000))],
            [String("0123456€日9".repeat(1000))],
            [String("short1".to_string())],
        ]
    );
}

#[test]
fn test_xls_split_surrogate_pair() {
    // Test that an emoji whose surrogate pair is split over two records of the
    // shared string table is read as one character.
    let mut excel: Xls<_> = wb("split_surrogate_pair.xls");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String(format!("a{}", "\u{1F600}".repeat(4200)))],
            [String("next".to_string())],
        ]
    );
}

#[test]
fn test_xls_formula_relative_references() {
    // Test that relative, absolute and mixed references, including those in
    // formulas filled down a column, are read from an xls file as the same
    // formulas as the xlsx file it was saved from.
    let mut xls: Xls<_> = wb("relative_references.xls");
    let mut xlsx: Xlsx<_> = wb("relative_references.xlsx");
    let formulas = xls.worksheet_formula("Sheet1").unwrap();
    assert_eq!(formulas, xlsx.worksheet_formula("Sheet1").unwrap());

    let formula_at = |pos| formulas.get_value(pos).map(std::string::String::as_str);
    assert_eq!(formula_at((0, 5)), Some("$A2+B$1")); // F1.
    assert_eq!(formula_at((2, 5)), Some("SUM($A2:B$3)")); // F3.
    assert_eq!(formula_at((4, 5)), Some("Data!$B2+Data!C$1")); // F5.
    assert_eq!(formula_at((5, 5)), Some("SUM(Data!$A1:B$4)")); // F6.
    assert_eq!(formula_at((6, 7)), Some("$A7*B$1+C7")); // H7.
    assert_eq!(formula_at((6, 8)), Some("SUM(A$1:$B7)")); // I7.
}

#[test]
fn test_xls_formula_shared_formulas() {
    // Test that formulas filled down a column are read from an xls file with
    // their references adjusted for each cell. Column M has two filled ranges,
    // M10:M21 and M26:M36, and column AA has one, AA10:AA92.
    let mut excel: Xls<_> = wb("optional_records.xls");
    let formulas = excel.worksheet_formula("Orig Sched").unwrap();
    assert_eq!(formulas.used_cells().count(), 112);

    let formula_at = |pos| formulas.get_value(pos).map(std::string::String::as_str);
    assert_eq!(formula_at((9, 12)), Some("N10/1000")); // M10.
    assert_eq!(formula_at((20, 12)), Some("N21/1000")); // M21.
    assert_eq!(formula_at((25, 12)), Some("N26/1000")); // M26.
    assert_eq!(formula_at((35, 12)), Some("N36/1000")); // M36.
    assert_eq!(formula_at((38, 12)), Some("SUBTOTAL(9,M9:M38)")); // M39.

    assert_eq!(formula_at((9, 26)), Some("N10")); // AA10.
    assert_eq!(formula_at((40, 26)), Some("N41")); // AA41.
    assert_eq!(formula_at((91, 26)), Some("N92")); // AA92.
}

#[test]
fn test_xls_formula_shared_formula_references() {
    // Test that cells that point to a shared formula in an xls file get the
    // formula with its references adjusted for the cell position. See issue
    // #443.
    let mut xls: Xls<_> = wb("readformulas.xls");
    let names = xls.sheet_names().to_owned();
    let formulas = xls.worksheet_formula(&names[0]).unwrap();
    assert_eq!(formulas.used_cells().count(), 805);

    let formula_at = |pos| formulas.get_value(pos).map(std::string::String::as_str);
    assert_eq!(formula_at((6, 1)), Some("AA7"));
    assert_eq!(formula_at((6, 2)), Some("AB7"));
    assert_eq!(formula_at((6, 3)), Some("Z7"));
    assert_eq!(formula_at((6, 9)), Some("G7+20*2-5.2-4.9-6.4-5"));
}

#[test]
fn test_xls_formula_shared_and_array_formulas() {
    // Test that formulas filled down a column are read from an xls file with
    // their references adjusted for each cell, and that an array formula is
    // returned for every cell of its range. Both should match the xlsx file
    // saved from the same workbook.
    // See pull request #712.
    let mut xls: Xls<_> = wb("shared_formulas.xls");
    let mut xlsx: Xlsx<_> = wb("shared_formulas.xlsx");

    for sheet in ["Sheet1", "Data"] {
        let formulas = xls.worksheet_formula(sheet).unwrap();
        let expected = xlsx.worksheet_formula(sheet).unwrap();
        for (row, col, formula) in expected.used_cells() {
            let pos = (row as u32, col as u32);
            assert_eq!(formulas.get_value(pos), Some(formula), "{sheet} {pos:?}");
        }
    }

    let formulas = xls.worksheet_formula("Sheet1").unwrap();
    assert_eq!(formulas.used_cells().count(), 1202);

    let formula_at = |pos| formulas.get_value(pos).map(std::string::String::as_str);
    assert_eq!(formula_at((0, 1)), Some("$A1*C$1+A1")); // B1.
    assert_eq!(formula_at((0, 5)), Some("A1:A3*2")); // F1.
    assert_eq!(formula_at((2, 5)), Some("A1:A3*2")); // F3.
    assert_eq!(formula_at((199, 1)), Some("$A200*C$1+A200")); // B200.
    assert_eq!(
        formula_at((199, 3)),
        Some("IF(A200>=100,A200>B200,A200<=C$1)") // D200.
    );
    assert_eq!(formula_at((199, 4)), Some("Data!B200+SUM(Data!$A$4:B200)")); // E200.
    assert_eq!(formula_at((199, 6)), Some("A199-$A$1")); // G200.
}

#[test]
fn test_xls_formula_values() {
    // Test that the cached values of formula cells are read correctly.
    // See issue #304.
    let mut wb: Xls<_> = wb("xls_formula.xls");
    let rge = wb.worksheet_range("Sheet1").unwrap();
    let mut rows = rge.rows();
    assert_eq!(rows.next(), Some(&[Data::Float(10.)][..]));
    assert_eq!(rows.next(), Some(&[Data::Float(20.)][..]));
    assert_eq!(rows.next(), Some(&[Data::Float(110.)][..]));
    assert_eq!(rows.next(), Some(&[Data::Float(65.)][..]));
    assert_eq!(rows.next(), None);
}

#[test]
fn test_xls_string_reference_values() {
    // Test that cells referencing string cells return the string value.
    // See issue #334.
    let mut wb: Xls<_> = wb("xls_ref_String.xls");
    let rge = wb.worksheet_range("Sheet1").unwrap();
    let mut rows = rge.rows();
    assert_eq!(rows.next(), Some(&[Data::String("aa".into())][..]));
    assert_eq!(rows.next(), Some(&[Data::String("bb".into())][..]));
    assert_eq!(rows.next(), Some(&[Data::String("aa".into())][..]));
    assert_eq!(rows.next(), Some(&[Data::String("bb".into())][..]));
    assert_eq!(rows.next(), None);
}

#[test]
fn test_xlsm_vba_shift_jis() {
    // Test that a VBA project written in Shift-JIS is decoded. See issue #281.
    let mut excel: Xlsx<_> = wb("vba_shift_jis.xlsm");

    let vba = excel.vba_project().unwrap().unwrap();
    assert_eq!(
        vba.get_module("testVBA").unwrap(),
        "Attribute VB_Name = \"testVBA\"\r\nPublic Sub test()\r\n    MsgBox \"Hello from \
         vba!\"\r\nEnd Sub\r\n"
    );
}

#[test]
fn test_xls_unrecognized_error_0x3() {
    // Test that an xls file that failed with "Unrecognized error: 0x3" opens.
    // See issue #343.
    let _: Xls<_> = wb("unrecognized_error_0x3.xls");
}

#[test]
fn test_xlsx_sheets_metadata() {
    // Test that the sheet names, types and visibility are read from an xlsx
    // file.
    let workbook: Xlsx<_> = wb("any_sheets.xlsx");

    assert_eq!(
        workbook.sheets_metadata(),
        &[
            Sheet {
                name: "Visible".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Visible
            },
            Sheet {
                name: "Hidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Hidden
            },
            Sheet {
                name: "VeryHidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::VeryHidden
            },
            Sheet {
                name: "Chart".to_string(),
                typ: SheetType::ChartSheet,
                visible: SheetVisible::Visible
            },
        ]
    );
}

#[test]
fn test_xlsb_sheets_metadata() {
    // Test that the sheet names, types and visibility are read from an xlsb
    // file.
    let workbook: Xlsb<_> = wb("any_sheets.xlsb");

    assert_eq!(
        workbook.sheets_metadata(),
        &[
            Sheet {
                name: "Visible".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Visible
            },
            Sheet {
                name: "Hidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Hidden
            },
            Sheet {
                name: "VeryHidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::VeryHidden
            },
            Sheet {
                name: "Chart".to_string(),
                typ: SheetType::ChartSheet,
                visible: SheetVisible::Visible
            },
        ]
    );
}

#[test]
fn test_xls_sheets_metadata() {
    // Test that the sheet names, types and visibility, and the VBA project
    // references and module names, are read from an xls file.
    let mut workbook: Xls<_> = wb("any_sheets.xls");

    assert_eq!(
        workbook.sheets_metadata(),
        &[
            Sheet {
                name: "Visible".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Visible
            },
            Sheet {
                name: "Hidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Hidden
            },
            Sheet {
                name: "VeryHidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::VeryHidden
            },
            Sheet {
                name: "Chart".to_string(),
                typ: SheetType::ChartSheet,
                visible: SheetVisible::Visible
            },
        ]
    );
    let vba = workbook.vba_project().unwrap().unwrap();
    let references = vba.get_references();
    assert_eq!(
        references,
        [
            Reference {
                name: "stdole".to_string(),
                description: "OLE Automation".to_string(),
                path: "C:\\Windows\\System32\\stdole2.tlb".into(),
            },
            Reference {
                name: "Office".to_string(),
                description: "Microsoft Office 16.0 Object Library".to_string(),
                path: "C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL".into(),
            },
        ],
    );
    assert_eq!(
        vba.get_module_names(),
        ["Диаграмма4", "Лист1", "Лист2", "Лист3",],
    );
}

#[test]
fn test_ods_sheets_metadata() {
    // Test that the sheet names, types and visibility are read from an ods
    // file, which has no very hidden or chart sheets.
    let workbook: Ods<_> = wb("any_sheets.ods");

    assert_eq!(
        workbook.sheets_metadata(),
        &[
            Sheet {
                name: "Visible".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Visible
            },
            Sheet {
                name: "Hidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Hidden
            },
            // ODS doesn't support Very Hidden
            Sheet {
                name: "VeryHidden".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Hidden
            },
            // ODS doesn't support chartsheet
            Sheet {
                name: "Chart".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Visible
            },
        ]
    );
}

#[test]
fn test_xls_worksheets_in_workbook_order() {
    // Test that worksheets() returns the sheets of an xls file in the order of
    // the workbook, like sheet_names(), and not sorted by name.
    let mut workbook: Xls<_> = wb("any_sheets.xls");

    let worksheets = workbook.worksheets();
    let names: Vec<&str> = worksheets.iter().map(|(name, _)| name.as_str()).collect();
    assert_eq!(names, ["Visible", "Hidden", "VeryHidden", "Chart"]);

    for (name, range) in &worksheets {
        assert_eq!(range, &workbook.worksheet_range(name).unwrap());
    }
}

#[test]
fn test_ods_worksheets_in_workbook_order() {
    // Test that worksheets() returns the sheets of an ods file in the order of
    // the workbook, like sheet_names(), and not sorted by name.
    let mut workbook: Ods<_> = wb("any_sheets.ods");

    let worksheets = workbook.worksheets();
    let names: Vec<&str> = worksheets.iter().map(|(name, _)| name.as_str()).collect();
    assert_eq!(names, ["Visible", "Hidden", "VeryHidden", "Chart"]);

    for (name, range) in &worksheets {
        assert_eq!(range, &workbook.worksheet_range(name).unwrap());
    }
}

#[test]
fn test_all_macro_sheets() {
    // Test that Excel 4.0 macro sheets and international macro sheets are read
    // as macro sheets, along with their cells and formulas. The files are the
    // same workbook saved by Excel in each format. See issue #802.
    for test_file in ["macro_sheets.xlsm", "macro_sheets.xlsb", "macro_sheets.xls"] {
        let mut workbook = open_workbook_auto(test_path(test_file)).unwrap();

        assert_eq!(
            workbook.sheets_metadata(),
            &[
                Sheet {
                    name: "Data".to_string(),
                    typ: SheetType::WorkSheet,
                    visible: SheetVisible::Visible
                },
                Sheet {
                    name: "Macro1".to_string(),
                    typ: SheetType::MacroSheet,
                    visible: SheetVisible::Visible
                },
                Sheet {
                    name: "Intl1".to_string(),
                    typ: SheetType::MacroSheet,
                    visible: SheetVisible::Visible
                },
            ]
        );

        let range = workbook.worksheet_range("Macro1").unwrap();
        range_eq!(range, [[Bool(false)], [Bool(false)]]);
        let formulas = workbook.worksheet_formula("Macro1").unwrap();
        range_eq!(
            formulas,
            [["ECHO(FALSE)".to_string()], ["RETURN()".to_string()]]
        );

        let range = workbook.worksheet_range("Intl1").unwrap();
        range_eq!(range, [[Bool(false)]]);
        let formulas = workbook.worksheet_formula("Intl1").unwrap();
        range_eq!(formulas, [["RETURN()".to_string()]]);
    }
}

#[test]
fn test_xlsx_password_protected() {
    // Test that a password protected xlsx file returns XlsxError::Password.
    // See issue #102.
    let path = test_path("password_protected.xlsx");
    assert!(
        matches!(
            open_workbook::<Xlsx<_>, _>(path),
            Err(calamine::XlsxError::Password)
        ),
        "Is expected to return XlsxError::Password error"
    );
}

#[test]
fn test_xls_biff5_text_not_truncated() {
    // Test that strings in a BIFF5 file are not truncated. See issue #374.
    let mut workbook: Xls<_> = wb("biff5_write.xls");

    let first_sheet_name = workbook.sheet_names().first().unwrap().to_owned();

    assert_eq!("SheetJS", first_sheet_name);

    let range = workbook.worksheet_range(&first_sheet_name).unwrap();
    let second_row = range.rows().nth(1).unwrap();
    let cell_text = second_row.get(3).unwrap().to_string();

    assert_eq!("sheetjs", cell_text);
}

#[test]
fn test_xls_password_protected() {
    // Test that a password protected xls file returns XlsError::Password.
    // See issue #385.
    let path = test_path("password_protected.xls");
    assert!(
        matches!(
            open_workbook::<Xls<_>, _>(path),
            Err(calamine::XlsError::Password)
        ),
        "Is expected to return XlsError::Password error"
    );
}

#[test]
fn test_xlsb_password_protected() {
    // Test that a password protected xlsb file returns XlsbError::Password.
    let path = test_path("password_protected.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Password)
        ),
        "Is expected to return XlsbError::Password error"
    );
}

#[test]
fn test_ods_password_protected() {
    // Test that a password protected ods file returns OdsError::Password.
    let path = test_path("password_protected.ods");
    assert!(
        matches!(
            open_workbook::<Ods<_>, _>(path),
            Err(calamine::OdsError::Password)
        ),
        "Is expected to return OdsError::Password error"
    );
}

#[test]
fn test_xlsx_multiple_formulas() {
    // Test that all formulas in a sheet are read by worksheet_formula().
    // See issue #384.
    let mut workbook: Xlsx<_> = wb("formula.issue.xlsx");

    // first check values
    let range = workbook.worksheet_range("Sheet1").unwrap();
    let expected = [
        (0, 0, Data::Float(23.)),
        (0, 2, Data::Float(23.)),
        (12, 6, Data::Float(2.)),
        (13, 9, Data::String("US".into())),
    ];
    let expected = expected
        .iter()
        .map(|(r, c, v)| (*r, *c, v))
        .collect::<Vec<_>>();
    assert_eq!(range.used_cells().collect::<Vec<_>>(), expected);

    // check formula
    let formula = workbook.worksheet_formula("Sheet1").unwrap();
    let formula = formula
        .used_cells()
        .map(|(r, c, v)| (r, c, v.as_str()))
        .collect::<Vec<_>>();
    let expected = [
        (0, 0, "C1+E5"),
        // (0, 2, Data::Float(23.)),
        (12, 6, "SUM(1+1)"),
        (
            13,
            9,
            "IF(OR(Q22=\"\",Q22=\"United States\"),\"US\",\"Foreign\")",
        ),
    ];
    assert_eq!(formula, expected)
}

#[test]
fn test_xlsx_empty_tables() {
    // Test that load_tables() on a file without tables gives an empty list.
    // See issue #401.
    let mut excel: Xlsx<_> = wb("date.xlsx");
    excel.load_tables().unwrap();
    let tables = excel.table_names();
    assert!(tables.is_empty());
}

#[test]
fn test_xlsx_table_header_and_totals_rows() {
    // Test that the header and totals rows of a table are left out of its
    // data, and that a table with no data rows, or with counts larger than
    // the table, has empty data instead of panicking.
    let mut excel: Xlsx<_> = wb("table_header_totals_rows.xlsx");
    excel.load_tables().unwrap();

    // A1:A5 with one header row and two totals rows has data in A2:A3.
    let table = excel.table_by_name("Table1").unwrap();
    assert_eq!(table.data().start(), Some((1, 0)));
    range_eq!(table.data(), [[Float(1.0)], [Float(2.0)]]);

    // A1:A5 with no header row and one totals row has data in A1:A4.
    let table = excel.table_by_name("Table7").unwrap();
    assert_eq!(table.data().start(), Some((0, 0)));
    range_eq!(
        table.data(),
        [
            [String("Column1".to_string())],
            [Float(1.0)],
            [Float(2.0)],
            [Float(3.0)]
        ]
    );

    for name in ["Table2", "Table3", "Table4", "Table5", "Table6"] {
        let table = excel.table_by_name(name).unwrap();
        assert!(table.data().is_empty(), "{name}");

        let table = excel.table_by_name_ref(name).unwrap();
        assert!(table.data().is_empty(), "{name}");
    }
}

#[test]
fn test_xlsx_array_formula() {
    // Test that an array formula is returned for every cell of its range, and
    // not only for the top-left cell where it is stored.
    let mut excel: Xlsx<_> = wb("shared_formulas.xlsx");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    assert_eq!(formulas.used_cells().count(), 1202);

    let formula_at = |pos| formulas.get_value(pos).map(std::string::String::as_str);
    assert_eq!(formula_at((0, 5)), Some("A1:A3*2")); // F1.
    assert_eq!(formula_at((1, 5)), Some("A1:A3*2")); // F2.
    assert_eq!(formula_at((2, 5)), Some("A1:A3*2")); // F3.
    assert_eq!(formula_at((3, 5)), Some("")); // F4.

    // The streaming reader also returns the formula with each cell's value.
    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();
    let mut array_cells = Vec::new();
    while let Some(cell) = reader.next_cell_with_formula().unwrap() {
        if cell.pos.1 == 5 && cell.pos.0 < 4 {
            array_cells.push((cell.pos, cell.value, cell.formula));
        }
    }
    let formula = Some("A1:A3*2".to_string());
    assert_eq!(
        array_cells,
        vec![
            ((0, 5), DataRef::Float(2.0), formula.clone()),
            ((1, 5), DataRef::Float(4.0), formula.clone()),
            ((2, 5), DataRef::Float(6.0), formula),
        ]
    );
}

#[test]
fn test_xlsx_shared_formula_dragged() {
    // Test that dragged (shared) formulas are expanded for each cell.
    // See issue #391.
    let mut excel: Xlsx<_> = wb("shared_formula_dragged.xlsx");
    let mut expect = Range::<std::string::String>::new((1, 0), (6, 0));
    for (i, cell) in ["A1+1", "A2+1", "A3+1", "A4+1", "A5+1", "A6+1"]
        .iter()
        .enumerate()
    {
        expect.set_value((1 + i as u32, 0), cell.to_string());
    }
    let res = excel.worksheet_formula("Sheet1").unwrap();
    assert_eq!(expect.start(), res.start());
    assert_eq!(expect.end(), res.end());
    assert!(expect.cells().eq(res.cells()));
}

// Test that the streaming cell and formula reader expands Excel-resaved shared
// formulas while reading values in one pass. See pull request #654.
#[test]
fn test_xlsx_cell_reader_expands_excel_resaved_shared_formulas() {
    let mut excel: Xlsx<_> = wb("shared_formula_simple.xlsx");
    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();

    let a1 = reader.next_cell_with_formula().unwrap().unwrap();
    assert_eq!(a1.pos, (0, 0));
    assert_eq!(a1.value, DataRef::Float(1.0));
    assert_eq!(a1.formula, None);

    let b1 = reader.next_cell_with_formula().unwrap().unwrap();
    assert_eq!(b1.pos, (0, 1));
    assert_eq!(b1.value, DataRef::Float(2.0));
    assert_eq!(b1.formula, Some("A1*2".to_string()));

    let _a2 = reader.next_cell_with_formula().unwrap().unwrap();
    let b2 = reader.next_cell_with_formula().unwrap().unwrap();
    assert_eq!(b2.pos, (1, 1));
    assert_eq!(b2.value, DataRef::Float(4.0));
    assert_eq!(b2.formula, Some("A2*2".to_string()));

    let _a3 = reader.next_cell_with_formula().unwrap().unwrap();
    let b3 = reader.next_cell_with_formula().unwrap().unwrap();
    assert_eq!(b3.pos, (2, 1));
    assert_eq!(b3.value, DataRef::Float(6.0));
    assert_eq!(b3.formula, Some("A3*2".to_string()));
    assert!(reader.next_cell_with_formula().unwrap().is_none());
}

#[test]
fn test_xlsx_cell_reader_reports_excel_resaved_shared_formula_metadata() {
    // Test that the streaming reader reports shared formula metadata for the
    // anchor cell and the derived cells.
    let mut excel: Xlsx<_> = wb("shared_formula_simple.xlsx");
    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();

    let a1 = reader.next_cell_with_formula_metadata().unwrap().unwrap();
    assert_eq!(a1.pos, (0, 0));
    assert!(a1.formula.is_none());

    let b1 = reader.next_cell_with_formula_metadata().unwrap().unwrap();
    assert_eq!(b1.pos, (0, 1));
    assert_eq!(
        b1.formula,
        Some(XlsxFormulaMetadata::Shared {
            shared_index: 0,
            range: Some(Dimensions::new((0, 1), (2, 1))),
            formula: "A1*2".to_string(),
        })
    );

    let _a2 = reader.next_cell_with_formula_metadata().unwrap().unwrap();
    let b2 = reader.next_cell_with_formula_metadata().unwrap().unwrap();
    assert_eq!(
        b2.formula,
        Some(XlsxFormulaMetadata::SharedDerived { shared_index: 0 })
    );

    let _a3 = reader.next_cell_with_formula_metadata().unwrap().unwrap();
    let b3 = reader.next_cell_with_formula_metadata().unwrap().unwrap();
    assert_eq!(
        b3.formula,
        Some(XlsxFormulaMetadata::SharedDerived { shared_index: 0 })
    );
    assert!(reader.next_cell_with_formula_metadata().unwrap().is_none());
}

#[test]
fn test_xlsx_worksheet_formula_expands_excel_resaved_shared_formulas() {
    // Test that worksheet_formula() expands Excel-resaved shared formulas.
    let mut excel: Xlsx<_> = wb("shared_formula_simple.xlsx");
    let formula = excel.worksheet_formula("Sheet1").unwrap();

    assert_eq!(formula.get_value((0, 1)), Some(&"A1*2".to_string()));
    assert_eq!(formula.get_value((1, 1)), Some(&"A2*2".to_string()));
    assert_eq!(formula.get_value((2, 1)), Some(&"A3*2".to_string()));
}

#[test]
fn test_xlsx_cell_reader_streams_excel_resaved_shared_formula_bench_fixture() {
    // Test that the streaming reader expands every shared formula in the
    // benchmark fixture.
    let mut excel: Xlsx<_> = wb("shared_formula_bench.xlsx");
    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();

    let mut formula_count = 0usize;
    let mut last_formula = None;
    while let Some(record) = reader.next_cell_with_formula().unwrap() {
        if record.formula.is_some() {
            formula_count += 1;
            last_formula = record.formula;
        }
    }

    assert_eq!(formula_count, 100);
    assert_eq!(last_formula, Some("A100*2".to_string()));
}

#[test]
fn test_xlsx_non_ascii_shared_formula() {
    // Test that a shared formula containing UTF-8 characters is incremented for
    // each cell. See issue #553.
    let mut excel: Xlsx<_> = wb("non_ascii_shared_formula.xlsx");
    let formula = excel.worksheet_formula("Sheet1").unwrap();
    assert!(formula
        .cells()
        .all(|(_, _, x)| x == r#"IF(ROW()>5,"한글","영어")"#))
}

#[test]
fn test_xlsx_shared_formula_function_names() {
    // Test that shared formula expansion leaves function names like LOG10
    // unchanged. See issue #644.
    let mut excel: Xlsx<_> = wb("shared_formula_function_names.xlsx");
    let formula = excel.worksheet_formula("Sheet1").unwrap();
    for (row, _, f) in formula.cells() {
        assert_eq!(f, &format!("LOG10(ABS(A{})+1)", row + 1));
    }
}

#[test]
fn test_xlsx_shared_formula_quoted_names() {
    // Test that shared formula expansion leaves sheet names and table columns
    // that contain a cell reference, like Q1, unchanged. See issue #884.
    let mut excel: Xlsx<_> = wb("shared_formula_quoted_names.xlsx");
    let formula = excel.worksheet_formula("Sheet1").unwrap();
    for row in 1..=3 {
        let expected = [
            format!("'Q1'!B{row}+1"),
            format!("'Sales FY24'!B{row}+1"),
            format!("SUM(Table1[Q1])+B{row}"),
        ];
        for (col, expected) in (3..).zip(&expected) {
            assert_eq!(formula.get_value((row - 1, col)), Some(expected));
        }
    }
}

#[test]
fn test_xlsx_non_monotonic_si_shared_formula() {
    // Test that shared formulas are expanded when the si numbers do not
    // increase monotonically. The file was edited by hand so that si 0 and si 1
    // are swapped.
    let mut excel: Xlsx<_> = wb("non_monotonic_si.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();
    let formula = excel.worksheet_formula("Sheet1").unwrap();

    let expected_values = [
        [Float(1.), Float(2.), Float(3.)],
        [Float(2.), Float(4.), Float(6.)],
        [Float(3.), Float(6.), Float(9.)],
        [Float(4.), Float(8.), Float(12.)],
        [Float(5.), Float(10.), Float(15.)],
        [Float(6.), Float(12.), Float(18.)],
    ];
    range_eq!(range, expected_values);

    let expected_formulas = [
        ["A1+1", "B1+2", "C1+3"],
        ["A2+1", "B2+2", "C2+3"],
        ["A3+1", "B3+2", "C3+3"],
        ["A4+1", "B4+2", "C4+3"],
        ["A5+1", "B5+2", "C5+3"],
    ];

    for (row_idx, row) in expected_formulas.iter().enumerate() {
        for (col_idx, expected_formula) in row.iter().enumerate() {
            assert_eq!(
                formula.get_value((row_idx as u32 + 1, col_idx as u32)),
                Some(&expected_formula.to_string())
            );
        }
    }

    let mut excel: Xlsx<_> = wb("non_monotonic_si.xlsx");
    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();
    let mut streamed_formulas = Vec::new();
    while let Some(record) = reader.next_cell_with_formula().unwrap() {
        if let Some(formula) = record.formula {
            streamed_formulas.push((record.pos, formula));
        }
    }
    for (row_idx, row) in expected_formulas.iter().enumerate() {
        for (col_idx, expected_formula) in row.iter().enumerate() {
            let pos = (row_idx as u32 + 1, col_idx as u32);
            assert_eq!(
                streamed_formulas
                    .iter()
                    .find(|(cell_pos, _)| *cell_pos == pos)
                    .map(|(_, formula)| formula.as_str()),
                Some(*expected_formula)
            );
        }
    }

    let mut excel: Xlsx<_> = wb("non_monotonic_si.xlsx");
    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();
    let mut shared_metadata = Vec::new();
    while let Some(record) = reader.next_cell_with_formula_metadata().unwrap() {
        match record.formula {
            Some(XlsxFormulaMetadata::Shared { shared_index, .. }) => {
                shared_metadata.push((record.pos, "shared", shared_index))
            }
            Some(XlsxFormulaMetadata::SharedDerived { shared_index }) => {
                shared_metadata.push((record.pos, "derived", shared_index))
            }
            _ => {}
        }
    }
    assert!(shared_metadata.contains(&((2, 0), "shared", 1)));
    assert!(shared_metadata.contains(&((2, 1), "shared", 0)));
    assert!(shared_metadata.contains(&((2, 2), "shared", 2)));
    assert!(shared_metadata.contains(&((3, 0), "derived", 1)));
    assert!(shared_metadata.contains(&((3, 1), "derived", 0)));
    assert!(shared_metadata.contains(&((3, 2), "derived", 2)));
}

#[test]
fn test_xlsx_multi_axis_shared_formula() {
    // Test that a shared formula in B1:D2 expands in two dimensions.
    // See issue #565.
    let mut excel: Xlsx<_> = wb("multi_axis_shared_formula.xlsx");
    let formula = excel.worksheet_formula("Sheet1").unwrap();

    let expected_formulas = [["A1", "B1", "C1", "D1"], ["A2", "B2", "C2", "D2"]];

    for (row_idx, row) in expected_formulas.iter().enumerate() {
        for (col_idx, expected_formula) in row.iter().enumerate() {
            assert_eq!(
                formula.get_value((row_idx as u32, col_idx as u32)),
                Some(&expected_formula.to_string())
            );
        }
    }
}

#[test]
fn test_xlsx_shared_formula_reversed() {
    // Test that shared formulas created by dragging downwards and by dragging
    // upwards both expand correctly.
    let mut excel: Xlsx<_> = wb("shared_formula_reversed.xlsx");

    for sheet_name in &["Sheet1", "Sheet2"] {
        let range = excel.worksheet_range(sheet_name).unwrap();
        let formula = excel.worksheet_formula(sheet_name).unwrap();

        let expected_values = [Float(1.), Float(2.), Float(3.), Float(4.), Float(5.)];

        for (row_idx, expected_value) in expected_values.iter().enumerate() {
            assert_eq!(range.get_value((row_idx as u32, 1)), Some(expected_value));
        }

        let expected_formulas = ["A1", "A2", "A3", "A4", "A5"];

        for (row_idx, expected_formula) in expected_formulas.iter().enumerate() {
            assert_eq!(
                formula.get_value((row_idx as u32, 1)),
                Some(&expected_formula.to_string())
            );
        }
    }
}

#[test]
fn test_xlsx_shared_formula_large_index() {
    // Test that shared formulas with a very large `si` index, including the
    // largest 64-bit value, are read without a large allocation or a panic.
    let mut excel: Xlsx<_> = wb("shared_formula_large_index.xlsx");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formulas, [["C1+1", "D1*2"], ["C2+1", "D2*2"]]);
}

#[test]
fn test_xlsx_absolute_shared_formula() {
    // Test that absolute references in shared formulas are kept. B$1 dragged to
    // E3 should increment the column (B, C, D, E) but keep the row fixed at 1.
    // See issue #567.
    let mut excel: Xlsx<_> = wb("absolute_shared_formula.xlsx");
    let formula = excel.worksheet_formula("Sheet1").unwrap();

    let expected_formulas = [
        ["A$1", "B$1", "C$1", "D$1", "E$1"],
        ["A$1", "B$1", "C$1", "D$1", "E$1"],
        ["A$1", "B$1", "C$1", "D$1", "E$1"],
    ];

    for (row_idx, row) in expected_formulas.iter().enumerate() {
        for (col_idx, expected_formula) in row.iter().enumerate() {
            assert_eq!(
                formula.get_value((row_idx as u32, col_idx as u32)),
                Some(&expected_formula.to_string())
            );
        }
    }
}

#[test]
fn test_xlsx_column_row_ranges() {
    // Test that column and row ranges in formulas (e.g., E:F, 5:6) are read.
    let mut excel: Xlsx<_> = wb("column_row_ranges.xlsx");

    // Test column ranges (E:F, F:G, G:H)
    let formula = excel.worksheet_formula("Column ranges").unwrap();

    let expected_formulas = [
        ["SUM(E:F)", "SUM(F:G)", "SUM(G:H)"],
        ["SUM(E:F)", "SUM(F:G)", "SUM(G:H)"],
        ["SUM(E:F)", "SUM(F:G)", "SUM(G:H)"],
        ["SUM(E:F)", "SUM(F:G)", "SUM(G:H)"],
        ["SUM(E:F)", "SUM(F:G)", "SUM(G:H)"],
    ];

    for (row_idx, row) in expected_formulas.iter().enumerate() {
        for (col_idx, expected_formula) in row.iter().enumerate() {
            assert_eq!(
                formula.get_value((row_idx as u32, col_idx as u32)),
                Some(&expected_formula.to_string()),
                "Column ranges mismatch at ({}, {})",
                row_idx,
                col_idx
            );
        }
    }

    // Test row ranges (5:6, 6:7, 7:8)
    let formula = excel.worksheet_formula("Row ranges").unwrap();

    let expected_formulas = [
        ["SUM(5:6)", "SUM(5:6)", "SUM(5:6)", "SUM(5:6)", "SUM(5:6)"],
        ["SUM(6:7)", "SUM(6:7)", "SUM(6:7)", "SUM(6:7)", "SUM(6:7)"],
        ["SUM(7:8)", "SUM(7:8)", "SUM(7:8)", "SUM(7:8)", "SUM(7:8)"],
    ];

    for (row_idx, row) in expected_formulas.iter().enumerate() {
        for (col_idx, expected_formula) in row.iter().enumerate() {
            assert_eq!(
                formula.get_value((row_idx as u32, col_idx as u32)),
                Some(&expected_formula.to_string()),
                "Row ranges mismatch at ({}, {})",
                row_idx,
                col_idx
            );
        }
    }
}

#[test]
fn test_xlsx_empty_s_attribute() {
    // Test that cells with an empty `s` attribute are read. See issue #420.
    let mut excel: Xlsx<_> = wb("empty_s_attribute.xlsx");

    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("Name".to_string()), String("Value".to_string())],
            [String("John".to_string()), Float(1.)],
            [String("Sophia".to_string()), Float(2.)],
            [String("Peter".to_string()), Float(3.)],
            [String("Sam".to_string()), Float(4.)],
        ]
    );
}

#[test]
fn test_xlsx_chart_sheet_range() {
    // Test that reading the range of a chart sheet does not fail.
    // See issue #438.
    let mut excel: Xlsx<_> = wb("chart_sheet_range.xlsx");
    let _range = excel
        .worksheet_range("Chart1")
        .expect("could not open worksheet range");
}

#[test]
fn test_xls_merged_regions_memory_allocation() {
    // Test that an xls file with merged regions is read without a memory
    // allocation error. See issue #444.
    let mut excel: Xls<_> = wb("merged_regions_memory_allocation.xls"); // should not fail
    let range = excel
        .worksheet_range("Sheet1")
        .expect("could not open worksheet range");
    assert_eq!(range.get_size(), (10, 8));
}

#[test]
fn test_xlsx_formula_range_without_column_component() {
    // Test that reading formulas does not fail with
    // RangeWithoutColumnComponent. See issue #446.
    let mut excel: Xlsx<_> = wb("formula_range_without_column_component.xlsx");
    let _ = excel.worksheet_formula("Sheet1").unwrap(); // should not fail
}

#[test]
fn test_xlsx_worksheet_range_ref() {
    // Test that worksheet_range_at_ref() returns DataRef values for dates and
    // floats.
    let mut excel: Xlsx<_> = wb("date.xlsx");
    let range = excel.worksheet_range_at_ref(0).unwrap().unwrap();

    range_eq!(
        range,
        [
            [
                DataRef::DateTime(ExcelDateTime::new(
                    44197.0,
                    ExcelDateTimeType::DateTime,
                    false
                )),
                DataRef::Float(15.0)
            ],
            [
                DataRef::DateTime(ExcelDateTime::new(
                    44198.0,
                    ExcelDateTimeType::DateTime,
                    false
                )),
                DataRef::Float(16.0)
            ],
            [
                DataRef::DateTime(ExcelDateTime::new(
                    10.6320601851852,
                    ExcelDateTimeType::TimeDelta,
                    false
                )),
                DataRef::Float(17.0)
            ]
        ]
    );
}

#[test]
fn test_xlsb_worksheet_range_ref() {
    // Test that worksheet_range_at_ref() returns DataRef values for dates and
    // floats.
    let mut excel: Xlsb<_> = wb("date.xlsb");
    let range = excel.worksheet_range_at_ref(0).unwrap().unwrap();

    range_eq!(
        range,
        [
            [
                DataRef::DateTime(ExcelDateTime::new(
                    44197.0,
                    ExcelDateTimeType::DateTime,
                    false
                )),
                DataRef::Float(15.0)
            ],
            [
                DataRef::DateTime(ExcelDateTime::new(
                    44198.0,
                    ExcelDateTimeType::DateTime,
                    false
                )),
                DataRef::Float(16.0)
            ],
            [
                DataRef::DateTime(ExcelDateTime::new(
                    10.6320601851852,
                    ExcelDateTimeType::TimeDelta,
                    false
                )),
                DataRef::Float(17.0)
            ]
        ]
    );
}

#[test]
fn test_xlsx_header_row() {
    // Test that the header row option sets the start of the range and the first
    // row returned.
    struct TestCase<'a> {
        fixture_path: &'a str,
        header_row: HeaderRow,
        expected_start: (u32, u32),
        expected_end: (u32, u32),
        expected_first_row: &'a [Data],
        expected_total_cells: usize,
    }

    let test_cases = [
        TestCase {
            fixture_path: "header-row.xlsx",
            header_row: HeaderRow::FirstNonEmptyRow,
            expected_start: (2, 0),
            expected_end: (9, 3),
            expected_first_row: &[Empty, Empty, String("Note 1".to_string()), Empty],
            expected_total_cells: 32,
        },
        TestCase {
            fixture_path: "header-row.xlsx",
            header_row: HeaderRow::Row(0),
            expected_start: (0, 0),
            expected_end: (9, 3),
            expected_first_row: &[Empty, Empty, Empty, Empty],
            expected_total_cells: 40,
        },
        TestCase {
            fixture_path: "header-row.xlsx",
            header_row: HeaderRow::Row(8),
            expected_start: (8, 0),
            expected_end: (9, 3),
            expected_first_row: &[
                String("Columns".to_string()),
                String("Column A".to_string()),
                String("Column B".to_string()),
                String("Column C".to_string()),
            ],
            expected_total_cells: 8,
        },
        TestCase {
            fixture_path: "temperature.xlsx",
            header_row: HeaderRow::FirstNonEmptyRow,
            expected_start: (0, 0),
            expected_end: (2, 1),
            expected_first_row: &[String("label".to_string()), String("value".to_string())],
            expected_total_cells: 6,
        },
        TestCase {
            fixture_path: "temperature.xlsx",
            header_row: HeaderRow::Row(0),
            expected_start: (0, 0),
            expected_end: (2, 1),
            expected_first_row: &[String("label".to_string()), String("value".to_string())],
            expected_total_cells: 6,
        },
        TestCase {
            fixture_path: "temperature-in-middle.xlsx",
            header_row: HeaderRow::FirstNonEmptyRow,
            expected_start: (3, 1),
            expected_end: (5, 2),
            expected_first_row: &[String("label".to_string()), String("value".to_string())],
            expected_total_cells: 6,
        },
        TestCase {
            fixture_path: "temperature-in-middle.xlsx",
            header_row: HeaderRow::Row(0),
            expected_start: (0, 1),
            expected_end: (5, 2),
            expected_first_row: &[Empty, Empty],
            expected_total_cells: 12,
        },
    ];

    for TestCase {
        fixture_path,
        header_row,
        expected_start,
        expected_end,
        expected_first_row,
        expected_total_cells,
    } in test_cases
    {
        let context = format!("{fixture_path}: {header_row:?}");
        let mut excel: Xlsx<_> = wb(fixture_path);
        assert_eq!(
            excel.sheets_metadata(),
            &[Sheet {
                name: "Sheet1".to_string(),
                typ: SheetType::WorkSheet,
                visible: SheetVisible::Visible
            },],
            "{context}"
        );

        let range = excel
            .with_header_row(header_row)
            .worksheet_range("Sheet1")
            .unwrap();
        assert_eq!(range.start(), Some(expected_start), "{context}");
        assert_eq!(range.end(), Some(expected_end), "{context}");
        assert_eq!(
            range.rows().next().unwrap(),
            expected_first_row,
            "{context}"
        );
        assert_eq!(range.cells().count(), expected_total_cells, "{context}");
    }
}

#[test]
fn test_xlsx_read_twice_with_different_header_rows() {
    // Test that a sheet can be read twice with different header rows.
    let mut xlsx: Xlsx<_> = wb("any_sheets.xlsx");
    let _ = xlsx
        .with_header_row(HeaderRow::Row(2))
        .worksheet_range("Visible")
        .unwrap();
    let _ = xlsx
        .with_header_row(HeaderRow::Row(1))
        .worksheet_range("Visible")
        .unwrap();
}

#[test]
fn test_xlsb_header_row() {
    // Test that the header row option sets the start of the range for an xlsb
    // file.
    let mut xlsb: Xlsb<_> = wb("date.xlsb");
    assert_eq!(
        xlsb.sheets_metadata(),
        &[Sheet {
            name: "Sheet1".to_string(),
            typ: SheetType::WorkSheet,
            visible: SheetVisible::Visible
        }]
    );

    let first_line = [
        DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false,
        )),
        Float(15.0),
    ];
    let second_line = [
        DateTime(ExcelDateTime::new(
            44198.0,
            ExcelDateTimeType::DateTime,
            false,
        )),
        Float(16.0),
    ];

    let range = xlsb.worksheet_range("Sheet1").unwrap();
    assert_eq!(range.start(), Some((0, 0)));
    assert_eq!(range.end(), Some((2, 1)));
    assert_eq!(range.rows().next().unwrap(), &first_line);
    assert_eq!(range.rows().nth(1).unwrap(), &second_line);

    let range = xlsb
        .with_header_row(HeaderRow::Row(1))
        .worksheet_range("Sheet1")
        .unwrap();
    assert_eq!(range.start(), Some((1, 0)));
    assert_eq!(range.end(), Some((2, 1)));
    assert_eq!(range.rows().next().unwrap(), &second_line);
}

#[test]
fn test_xls_header_row() {
    // Test that the header row option sets the start of the range for an xls
    // file.
    let mut xls: Xls<_> = wb("date.xls");
    assert_eq!(
        xls.sheets_metadata(),
        &[Sheet {
            name: "Sheet1".to_string(),
            typ: SheetType::WorkSheet,
            visible: SheetVisible::Visible
        }]
    );

    let first_line = [
        DateTime(ExcelDateTime::new(
            44197.0,
            ExcelDateTimeType::DateTime,
            false,
        )),
        Int(15),
    ];
    let second_line = [
        DateTime(ExcelDateTime::new(
            44198.0,
            ExcelDateTimeType::DateTime,
            false,
        )),
        Int(16),
    ];

    let range = xls.worksheet_range("Sheet1").unwrap();
    assert_eq!(range.start(), Some((0, 0)));
    assert_eq!(range.end(), Some((2, 1)));
    assert_eq!(range.rows().next().unwrap(), &first_line);
    assert_eq!(range.rows().nth(1).unwrap(), &second_line);

    let range = xls
        .with_header_row(HeaderRow::Row(1))
        .worksheet_range("Sheet1")
        .unwrap();
    assert_eq!(range.start(), Some((1, 0)));
    assert_eq!(range.end(), Some((2, 1)));
    assert_eq!(range.rows().next().unwrap(), &second_line);
}

#[test]
fn test_ods_header_row() {
    // Test that the header row option sets the start of the range for an ods
    // file.
    let mut ods: Ods<_> = wb("date.ods");
    assert_eq!(
        ods.sheets_metadata(),
        &[Sheet {
            name: "Sheet1".to_string(),
            typ: SheetType::WorkSheet,
            visible: SheetVisible::Visible
        }]
    );

    let first_line = [DateTimeIso("2021-01-01".to_string()), Float(15.0)];
    let third_line = [DurationIso("PT10H10M10S".to_string()), Float(17.0)];

    let range = ods.worksheet_range("Sheet1").unwrap();
    assert_eq!(range.start(), Some((0, 0)));
    assert_eq!(range.end(), Some((3, 1)));
    assert_eq!(range.rows().next().unwrap(), &first_line);
    assert_eq!(range.rows().nth(2).unwrap(), &third_line);

    let range = ods
        .with_header_row(HeaderRow::Row(2))
        .worksheet_range("Sheet1")
        .unwrap();
    assert_eq!(range.start(), Some((2, 0)));
    assert_eq!(range.end(), Some((3, 1)));
    assert_eq!(range.rows().next().unwrap(), &third_line);
}

#[test]
fn test_ods_header_row_past_last_used_row() {
    // Test that a header row past the last used row returns an empty range
    // instead of panicking. See issue #920.
    let mut ods: Ods<_> = wb("header-row-past-end.ods");
    let range = ods.worksheet_range("Z").unwrap();
    assert_eq!(range.start(), Some((2, 0)));
    assert_eq!(range.end(), Some((6, 2)));

    let range = ods
        .with_header_row(HeaderRow::Row(6))
        .worksheet_range("Z")
        .unwrap();
    assert_eq!(range.start(), Some((6, 0)));
    assert_eq!(range.end(), Some((6, 2)));

    let range = ods
        .with_header_row(HeaderRow::Row(10))
        .worksheet_range("Z")
        .unwrap();
    assert_eq!(range, Range::empty());
}

#[test]
fn test_ods_repeated_empty_cells() {
    // Test that single and multiple repeated empty rows in an ods file are
    // expanded.
    for fixture_path in ["single-empty.ods", "multi-empty.ods"] {
        let mut ods: Ods<_> = wb(fixture_path);
        let range = ods.worksheet_range_at(0).unwrap().unwrap();
        range_eq!(
            range,
            [
                [String("StringCol".to_string())],
                [String("bbb".to_string())],
                [String("ccc".to_string())],
                [String("ddd".to_string())],
                [String("eee".to_string())],
                [Empty],
                [Empty],
                [Empty],
                [Empty],
                [Empty],
                [Empty],
                [Empty],
                [String("zzz".to_string())],
            ],
            format!(" in {fixture_path}")
        );
    }
}

#[test]
fn test_ods_with_annotations() {
    // Test that cell annotations in an ods file are not read as cell text.
    let mut ods: Ods<_> = wb("with-annotation.ods");
    let range = ods.worksheet_range("table1").unwrap();
    range_eq!(range, [[String("cell a.1".to_string())],]);
}

#[test]
fn test_ods_with_drawings() {
    // Test that images and shapes that are anchored to a cell in an ods file
    // are not read as cell text.
    let mut ods: Ods<_> = wb("ods_drawings.ods");
    let range = ods.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("image".to_string())],
            [String("titled image".to_string())],
            [String("shape".to_string())],
            [String("no drawing".to_string())],
        ]
    );
}

#[test]
fn test_ods_tabs_line_breaks() {
    // Test that tabs, line breaks and repeated spaces in ods cells are read as
    // written.
    let mut ods: Ods<_> = wb("ods_tabs_line_breaks.ods");
    let range = ods.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [String("tab\tchar".to_string())],
            [String("two\ttabs\t".to_string())],
            [String("line\nbreak".to_string())],
            [String("a  b".to_string())],
        ]
    );
}

#[test]
fn test_ods_large_space_count() {
    // Test that the spaces that text:s elements add to an ods cell are capped
    // at the maximum length of an Excel cell string, so that a large count
    // can't exhaust memory. See issue #847.
    let mut ods: Ods<_> = wb("ods_large_space_count.ods");
    let range = ods.worksheet_range("Sheet1").unwrap();
    let spaces = " ".repeat(32_767);

    range_eq!(
        range,
        [
            [String(format!("a{spaces}bc"))],
            [String("d   e".to_string())],
        ]
    );
}

#[test]
fn test_xlsx_no_header() {
    // Test that the header row option on a sheet without a header skips the
    // rows above it.
    let test_cases: [(HeaderRow, &[[Data; 2]]); 3] = [
        (
            HeaderRow::Row(0),
            &[
                [Empty, Empty],
                [Empty, Empty],
                [String("a".to_string()), Float(0.0)],
                [String("b".to_string()), Float(1.0)],
            ],
        ),
        (
            HeaderRow::Row(1),
            &[
                [Empty, Empty],
                [String("a".to_string()), Float(0.0)],
                [String("b".to_string()), Float(1.0)],
            ],
        ),
        (
            HeaderRow::Row(2),
            &[
                [String("a".to_string()), Float(0.0)],
                [String("b".to_string()), Float(1.0)],
            ],
        ),
    ];

    for (header_row, expected) in test_cases {
        let mut excel: Xlsx<_> = wb("no-header.xlsx");
        let range = excel
            .with_header_row(header_row)
            .worksheet_range_at(0)
            .unwrap()
            .unwrap();
        range_eq!(range, expected, format!(" for {header_row:?}"));
    }
}

#[test]
fn test_xlsx_string_ref() {
    // Test that a cell with a string reference to another sheet returns the
    // referenced string.
    let mut xlsx: Xlsx<_> = wb("string-ref.xlsx");
    let expected_range = [
        [String("col1".to_string())],
        [String("-8086931554011838357".to_string())],
    ];
    // first sheet
    range_eq!(xlsx.worksheet_range_at(0).unwrap().unwrap(), expected_range);
    // second sheet is the same with a cell reference to the first sheet
    range_eq!(xlsx.worksheet_range_at(1).unwrap().unwrap(), expected_range);
}

#[test]
fn test_xls_malformed_format() {
    // Test that an xls file with a malformed number format opens.
    let _xls: Xls<_> = wb("malformed_format.xls");
}

#[test]
fn test_xls_biff5_format_string_length() {
    // Test that BIFF5 Format records are read with an 8-bit string length so
    // that a "GENERAL" format isn't truncated and its numbers aren't read as
    // dates. See issue #870.
    let mut xls: Xls<_> = wb("malformed_format.xls");
    let range = xls.worksheet_range_at(0).unwrap().unwrap();

    assert_eq!(range.get((1, 0)), Some(&Int(1)));
    assert_eq!(range.get((1, 7)), Some(&Int(8)));
    assert!(range.used_cells().all(|(_, _, c)| !c.is_datetime()));
}

#[test]
fn test_xls_oom_allocation() {
    // Test that xls files with bogus allocation sizes open or fail with a Cfb
    // error instead of exhausting memory.
    let _xls: Xls<_> = wb("OOM_alloc.xls");
    let mut xls: Xls<_> = wb("OOM_alloc2.xls");
    let ws = xls.worksheets();
    assert_eq!(ws.len(), 1);
    assert_eq!(ws[0].0, "Colsale (Aug".to_string());

    // The cfb crate rejects the malformed compound file up front.
    let path = test_path("OOM_alloc3.xls");
    assert!(
        matches!(
            open_workbook::<Xls<_>, _>(path),
            Err(calamine::XlsError::Cfb(_))
        ),
        "Is expected to return a Cfb error"
    );
}

// Test that an SST table with an incorrect unique string count is read.
// See issue #548.
#[test]
fn test_xls_incorrect_sst_unique_count() {
    // Check for the string that appears last in the SST table: "11th May 2023".
    // This appears in cell C10 of each worksheet in the workbook.
    let mut xls: Xls<_> = wb("incorrect_sst_unique_count.xls");
    let range = xls.worksheet_range("System Level Data").unwrap();

    assert_eq!(
        range.get_value((9, 2)).unwrap(),
        &String("11th May 2023".into())
    );
}

// Test that an SST table that finishes with a complete, untruncated, string at
// the end of the block, and where the next string is in a CONTINUE block, is
// parsed. This is related to the previous test to ensure that the edge
// condition is met.
#[test]
fn test_xls_sst_continue() {
    let mut xls: Xls<_> = wb("sst_continue.xls");
    let range = xls.worksheet_range("Sheet1").unwrap();

    // Check for the string that appears last in the SST table.
    assert_eq!(
        range.get_value((135, 0)).unwrap(),
        &String("New CONTINUE block".into())
    );
}

#[test]
fn test_xls_sst_truncated_rich_extended_header() {
    // Test that SST strings with fRichSt or fExtSt set and truncated optional
    // header bytes return a length error instead of panicking. See issue #847.
    let cases = [
        ("sst_truncated_rich_header.xls", 2),
        ("sst_truncated_ext_header.xls", 4),
    ];
    for (name, expected_len) in cases {
        let path = test_path(name);
        assert!(
            matches!(
                open_workbook::<Xls<_>, _>(&path),
                Err(XlsError::Len {
                    typ: "rich extended string",
                    expected,
                    found: 0,
                }) if expected == expected_len
            ),
            "{name}: expected rich extended string length error"
        );
        assert!(open_workbook_auto(&path).is_err());
    }
}

#[test]
fn test_xls_sst_empty_continue() {
    // Test that an SST string followed by a zero-length CONTINUE record returns
    // an error instead of panicking. See issue #847.
    let path = test_path("sst_empty_continue.xls");
    assert!(matches!(
        open_workbook::<Xls<_>, _>(&path),
        Err(XlsError::ContinueRecordTooShort)
    ));
    assert!(open_workbook_auto(&path).is_err());
}

// Test that a part name in sentence case instead of camel case is found. The
// test file contains a sub-file called "xl/SharedStrings.xml" (note the
// uppercase S in Shared). This is allowed by "Office Open XML File Formats —
// Open Packaging Conventions" 6.2.2.3. See issue #419.
#[test]
fn test_xlsx_case_insensitive_part_name() {
    let mut xlsx: Xlsx<_> = wb("case_insensitive_part_name.xlsx");

    let range = xlsx.worksheet_range("Sheet1").unwrap();
    let expected_range = [[String("Hello".to_string())]];

    range_eq!(range, expected_range);
}

// Test that a part name in sentence case is found in an xlsb file. See the
// previous test for the details. See issue #419.
#[test]
fn test_xlsb_case_insensitive_part_name() {
    let mut xlsb: Xlsb<_> = wb("case_insensitive_part_name.xlsb");

    let range = xlsb.worksheet_range("Sheet1").unwrap();
    let expected_range = [[String("Hello".to_string())]];

    range_eq!(range, expected_range);
}

// Test that part names using a Windows-style backslash, for example
// "xl\_rels\workbook.xml.rels" instead of "xl/_rels/workbook.xml.rels", are
// found. See issue #530.
#[test]
fn test_xlsx_backward_slash_part_name() {
    let _: Xlsx<_> = wb("backward_slash_part_name.xlsx");
}

// Test that a shared string without a <t> sub-element is read as an empty
// string. This is unusual but valid according to the xlsx specification.
// See issue #573.
#[test]
fn test_xlsx_empty_shared_string() {
    let mut excel: Xlsx<_> = wb("empty_shared_string.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    range_eq!(
        range,
        [[String("abc".to_string())], [String("".to_string())]]
    );
}

// Test that a shared string cell without a <v> index is read as empty.
// See issue #607.
#[test]
fn test_xlsx_empty_shared_string_value() {
    let mut excel: Xlsx<_> = wb("empty_shared_string_value.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    range_eq!(
        range,
        [
            [
                String("Name".to_string()),
                String("City".to_string()),
                String("Status".to_string())
            ],
            [
                String("Alice".to_string()),
                Empty,
                String("Active".to_string())
            ],
            [Empty, String("Berlin".to_string()), Empty,]
        ]
    );
}

// Test that tables are loaded when the table reference ids are absolute instead
// of relative, i.e., "/xl/tables/table1.xml" instead of the Excel generated
// "../tables/table1.xml". See issue #587.
#[test]
fn test_xlsx_table_reference_ids() {
    let mut workbook: Xlsx<_> = wb("table_with_absolute_paths.xlsx");
    workbook.load_tables().unwrap();

    assert!(!workbook.table_names().is_empty());
}

// Test that a table whose element has the `insertRow` attribute set is read.
// See issue #589.
#[test]
fn test_xlsx_table_insertrow_attribute() {
    let mut workbook: Xlsx<_> = wb("table_with_insertrow_attribute.xlsx");
    workbook.load_tables().unwrap();

    let result = workbook.table_by_name("Table4");

    assert!(result.is_ok(), "Expected table_by_name to succeed");
}

// Test that the ods parser caps malicious repeat values that would otherwise
// cause memory exhaustion. See issue #594.
#[test]
fn test_ods_dos_protection() {
    // dos_protection.ods contains a malicious ODS file with excessive repeat values
    // (999999999 rows x 999999999 columns). The parser should reject this with a
    // cell limit error rather than hanging or exhausting memory.
    let path = test_path("dos_protection.ods");
    let ods: Result<Ods<_>, _> = open_workbook(&path);

    // The file should fail to parse because cell limit is exceeded
    let err = match ods {
        Ok(_) => panic!("Should return error for excessive cell count"),
        Err(e) => e,
    };

    // Verify it's the right error type
    let err_msg = format!("{err}");
    assert!(
        err_msg.contains("Cell limit exceeded"),
        "Error should indicate cell limit exceeded: {err_msg}"
    );
}

#[test]
fn test_ods_unclosed_table() {
    // Test that an ods file whose table:table element is never closed returns
    // an error instead of looping forever at the end of the xml. See issue #773.
    let path = test_path("unclosed_table.ods");
    assert!(
        matches!(
            open_workbook::<Ods<_>, _>(path),
            Err(calamine::OdsError::Eof("table:table"))
        ),
        "Is expected to return OdsError::Eof error"
    );
}

#[test]
fn test_xlsx_table_cell_limit() {
    // Test that a table whose range is larger than the cell limit returns an
    // error instead of allocating its full range.
    let mut excel: Xlsx<_> = wb("table_cell_limit.xlsx");
    excel.load_tables().unwrap();

    for name in ["Table1", "Table2"] {
        assert!(
            matches!(
                excel.table_by_name(name),
                Err(calamine::XlsxError::CellLimitExceeded { .. })
            ),
            "{name}"
        );
        assert!(
            matches!(
                excel.table_by_name_ref(name),
                Err(calamine::XlsxError::CellLimitExceeded { .. })
            ),
            "{name}"
        );
    }

    let table = excel.table_by_name("Table3").unwrap();
    range_eq!(
        table.data(),
        [[Float(1.0)], [Float(2.0)], [Float(3.0)], [Float(4.0)]]
    );
}

#[test]
fn test_xlsx_table_part_paths() {
    // Test that tables are found for a sheet at the root of the package and
    // for a sheet in `xl/` whose table is outside it.
    let mut excel: Xlsx<_> = wb("table_part_paths.xlsx");
    excel.load_tables().unwrap();
    assert_eq!(excel.table_names_in_sheet("Root"), ["Table1"]);
    assert_eq!(excel.table_names_in_sheet("Xl"), ["Table2"]);

    for name in ["Table1", "Table2"] {
        let table = excel.table_by_name(name).unwrap();
        range_eq!(table.data(), [[Float(1.0)]]);
    }
}

#[test]
fn test_xlsx_pivot_table_part_paths() {
    // Test that pivot tables are found for a sheet at the root of the package
    // and for a sheet in `xl/` whose pivot table is outside it.
    let mut excel: Xlsx<_> = wb("pivot_table_part_paths.xlsx");
    let pivot_tables = excel.pivot_tables().unwrap();
    let mut names = pivot_tables.get_pivot_tables_by_name_and_sheet();
    names.sort();
    assert_eq!(names, [("Root", "PivotTable1"), ("Xl", "PivotTable2")]);
}

#[test]
fn test_xlsx_pivot_table_meta_data() {
    // Test that pivot tables are listed by sheet and name and that each table
    // has its own data.
    let mut wb: Xlsx<_> = wb("pivots.xlsx");
    let pivot_tables = wb.pivot_tables().unwrap();
    let mut results = pivot_tables.get_pivot_tables_by_name_and_sheet();
    results.sort();
    let expected = vec![
        ("PivotSheet1", "PivotTable1"),
        ("PivotSheet2", "PivotTable2"),
        ("PivotSheet3", "PivotTable1"),
        ("PivotSheet4", "PivotTable5"),
        ("PivotSheet4", "PivotTable6"),
    ];
    assert_eq!(expected, results);

    let pivot_table_data_pt5: Vec<Vec<Data>> = wb
        .pivot_table_data(&pivot_tables, "PivotSheet4", "PivotTable5")
        .unwrap()
        .map(|val| val.unwrap())
        .collect();
    for (sheet_name, pt_name) in pivot_tables.get_pivot_tables_by_name_and_sheet() {
        if pt_name.eq("PivotTable5") {
            continue;
        }
        let pivot_table_data_other: Vec<Vec<Data>> = wb
            .pivot_table_data(&pivot_tables, sheet_name, pt_name)
            .unwrap()
            .map(|val| val.unwrap())
            .collect();
        assert_ne!(pivot_table_data_pt5, pivot_table_data_other);
    }
}

#[test]
fn test_xlsx_pivot_cache_data_mapping() {
    // Test that pivot cache records are mapped to the expected data values and
    // types.
    let mut wb: Xlsx<_> = wb("pivots.xlsx");
    let expected = vec![
        vec![
            String("Id".to_string()),
            String("Name".to_string()),
            String("Category".to_string()),
            String("Value".to_string()),
            String("Size".to_string()),
            String("Date".to_string()),
            String("Value / Size".to_string()),
            String("IsBlue".to_string()),
            String("Null".to_string()),
            String("Misc".to_string()),
        ],
        vec![
            Int(1),
            String("a".to_string()),
            String("blue".to_string()),
            Int(10),
            Float(1.78),
            DateTimeIso("2024-11-01T00:00:00".to_string()),
            Float(5.617977528089887),
            Bool(true),
            Empty,
            Empty,
        ],
        vec![
            Int(2),
            String("b".to_string()),
            String("blue".to_string()),
            Int(20),
            Float(2.012),
            DateTimeIso("2024-01-04T00:00:00".to_string()),
            Float(9.940357852882704),
            Bool(true),
            Empty,
            Float(2.012),
        ],
        vec![
            Int(3),
            String("c".to_string()),
            String("blue".to_string()),
            Int(15),
            Float(3.121),
            DateTimeIso("2024-01-31T00:00:00".to_string()),
            Float(4.806151874399231),
            Bool(true),
            Empty,
            DateTimeIso("2024-02-01T00:00:00".to_string()),
        ],
        vec![
            Int(4),
            String("d".to_string()),
            String("blue".to_string()),
            Int(20),
            Float(1.052),
            DateTimeIso("2024-01-21T00:00:00".to_string()),
            Float(19.011406844106464),
            Bool(true),
            Empty,
            Error(Div0),
        ],
        vec![
            Int(5),
            String("e".to_string()),
            String("blue".to_string()),
            Int(10),
            Float(3.102),
            DateTimeIso("2024-02-01T00:00:00".to_string()),
            Float(3.2237266279819474),
            Bool(true),
            Empty,
            Float(3.102),
        ],
        vec![
            Int(6),
            String("f".to_string()),
            String("yellow".to_string()),
            Int(5),
            Float(1.02),
            DateTimeIso("2024-01-01T00:00:00".to_string()),
            Float(4.901960784313726),
            Bool(false),
            Empty,
            Int(20),
        ],
        vec![
            Int(7),
            String("g".to_string()),
            String("yellow".to_string()),
            Int(10),
            Int(0),
            DateTimeIso("2024-01-11T00:00:00".to_string()),
            Error(Div0),
            Bool(false),
            Empty,
            Bool(true),
        ],
        vec![
            Int(8),
            String("h".to_string()),
            String("yellow".to_string()),
            Int(15),
            Float(4.031),
            DateTimeIso("1999-01-01T00:00:00".to_string()),
            Float(3.721161002232697),
            Bool(false),
            Empty,
            Int(5),
        ],
        vec![
            Int(9),
            String("i".to_string()),
            String("yellow".to_string()),
            Int(15),
            Float(1.0421),
            DateTimeIso("2024-12-01T00:00:00".to_string()),
            Float(14.394012090970156),
            Bool(false),
            Empty,
            Int(10),
        ],
        vec![
            Int(10),
            String("j".to_string()),
            String("yellow".to_string()),
            Int(5),
            Float(1.20452),
            DateTimeIso("2024-01-01T00:00:00".to_string()),
            Float(4.151031116129246),
            Bool(false),
            Empty,
            String("blue".to_string()),
        ],
    ];
    let pivot_tables = wb.pivot_tables().unwrap();
    let mut results = wb
        .pivot_table_data(&pivot_tables, "PivotSheet1", "PivotTable1")
        .unwrap();
    for expected_data in expected {
        assert_eq!(results.next().map(|m| m.unwrap()), Some(expected_data));
    }
}

#[test]
fn test_xlsx_pivot_cache_values() {
    // Test that inline and shared pivot cache values preserve escaped text,
    // numbers in scientific notation and cell errors. See issue #918.
    let mut wb: Xlsx<_> = wb("pivot_cache_values.xlsx");
    let tables = wb.pivot_tables().unwrap();
    let rows = wb
        .pivot_table_data(&tables, "S", "P")
        .unwrap()
        .skip(1)
        .collect::<Result<Vec<_>, _>>()
        .unwrap();

    assert_eq!(
        rows,
        [
            vec![
                String("A & B".to_string()),
                Float(0.001),
                Float(0.005),
                Error(NA),
                Error(Div0),
            ],
            vec![
                String("<shared>\r".to_string()),
                Float(200.0),
                Int(-42),
                Error(Ref),
                Error(Other("#A&B!".to_string())),
            ],
        ]
    );
}

#[test]
fn test_xlsx_pivot_table_cache_match() {
    // Test that two pivot tables sharing a cache return the same data.
    let mut wb: Xlsx<_> = wb("pivots.xlsx");
    let pivot_tables = wb.pivot_tables().unwrap();
    let results1 = wb
        .pivot_table_data(&pivot_tables, "PivotSheet1", "PivotTable1")
        .unwrap()
        .map(|val| val.unwrap())
        .collect::<Vec<_>>();
    let results2 = wb
        .pivot_table_data(&pivot_tables, "PivotSheet2", "PivotTable2")
        .unwrap()
        .map(|val| val.unwrap())
        .collect::<Vec<_>>();
    assert_eq!(results1, results2);
}

#[test]
fn test_xlsx_pivot_cache_definition_xml_error() {
    // Test that an XML error in a pivot cache definition is returned instead
    // of causing a panic.
    let mut wb: Xlsx<_> = wb("pivot_cache_definition_xml_error.xlsx");
    let pivot_tables = wb.pivot_tables().unwrap();
    let result = wb.pivot_table_data(&pivot_tables, "Sheet1", "PivotTable1");
    assert!(matches!(result, Err(calamine::XlsxError::Xml(_))));
}

#[test]
fn test_xls_vba_optional_records() {
    // Test that a VBA project with missing optional records is parsed.
    // See issue #581.
    let mut excel: Xls<_> = wb("optional_records.xls");
    let vba = excel.vba_project().unwrap().unwrap();
    let references = vba.get_references();
    assert_eq!(
        references,
        [
            Reference {
                name: "stdole".to_string(),
                description: "OLE Automation".to_string(),
                path: "C:\\WINNT\\System32\\StdOle2.Tlb".into(),
            },
            Reference {
                name: "MSForms".to_string(),
                description: "Microsoft Forms 2.0 Object Library".to_string(),
                path: "C:\\WINNT\\System32\\MSForms.TWD".into(),
            },
            Reference {
                name: "Office".to_string(),
                description: "Microsoft Office 8.0 Object Library".to_string(),
                path: "C:\\Program Files\\Microsoft Office\\Office\\MSO97.DLL".into(),
            },
        ]
    );
    let module_names = vba.get_module_names();
    assert_eq!(module_names, vec!["Sheet15"]);
}

#[test]
fn test_xls_biff5_defined_names_and_empty_sheets() {
    // Test that BIFF5 defined names and empty sheets are parsed with the BIFF5
    // byte layout rather than the BIFF8 one. See issue #612.
    let excel: Xls<_> = wb("misc_biff5_parsing.xls");
    assert_eq!(excel.sheet_names().len(), 11);
    assert_eq!(
        excel.defined_names(),
        [("test".to_string(), "Sheet10!$L$17".to_string())]
    );
}

#[test]
fn test_xls_biff5_formula_ptg_ref() {
    // Test that BIFF5 formula tokens are parsed with their BIFF5 sizes rather
    // than the BIFF8 ones. See pull request #643.
    let mut excel: Xls<_> = wb("biff5_formula_ptg_ref.xls");
    let formulas = excel.worksheet_formula("SheetJS").unwrap();
    assert_eq!(formulas.get_value((3, 1)), Some(&"$A$1".to_string()));
}

#[test]
fn test_xls_shared_formula_overlapping_ranges() {
    // Test that a shared formula is found from the cell that its PtgExp refers
    // to. The range of the formula in B3 is B3:B6, which is inside the range of
    // the formula in B1, B1:B8, but B4 belongs to the formula in B1.
    let mut excel: Xls<_> = wb("shared_formula_overlapping_ranges.xls");
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    let formulas = formulas.rows().map(|row| &*row[0]).collect::<Vec<_>>();
    assert_eq!(
        formulas,
        ["A1*2", "A2*2", "A3*3", "A4*2", "A5*3", "A6*3", "A7*2", "A8*2"]
    );
}

#[test]
fn test_xls_defined_name_with_array_constant() {
    // Test that a defined name formula is read from after the name and not from
    // the end of the record, where the values of an array constant follow it.
    // See issue #814.
    let excel: Xls<_> = wb("biff5_defined_name_array_constant.xls");
    assert_eq!(
        excel.defined_names(),
        [
            ("Prices".to_string(), "Unsupported ptg: 60".to_string()),
            ("Region".to_string(), "Data!$A$1:$B$2".to_string()),
        ]
    );
}

#[test]
fn test_xls_truncated_defined_name_formula() {
    // Test that a defined name formula shorter than its token returns an error
    // instead of panicking. See issue #814.
    let path = test_path("biff5_truncated_defined_name.xls");
    assert!(
        matches!(
            open_workbook::<Xls<_>, _>(path),
            Err(calamine::XlsError::Len { .. })
        ),
        "Expected XlsError::Len"
    );
}

#[test]
fn test_xls_truncated_ptgexp() {
    // Test that an xls file with a truncated PtgExp token (array/shared
    // formula) with 2 bytes instead of 4 is read.
    let mut excel: Xls<_> = wb("ptgexp-truncated-operand.xls");
    let range = excel.worksheet_range("Tab 1").unwrap();
    assert_eq!(range.get_size(), (23, 10));

    let formulas = excel.worksheet_formula("Tab 1").unwrap();
    assert_eq!(formulas.used_cells().count(), 22);
    assert_eq!(
        formulas.get_value((23, 0)).map(|s| s.as_str()),
        Some("CELL(\"filename\")")
    );
}

#[test]
fn test_xls_biff5_rich_text_string() {
    // Test that a BIFF5 RSTRING (rich text string) record is read. The file was
    // apparently produced by ABBYY FineReader.
    let mut wb: Xls<_> = wb("biff5-rich-text-string.xls");
    let range = wb.worksheet_range("Sheet1").unwrap();
    assert_eq!(
        range.get_value((0, 0)),
        Some(&String(
            "ELECTORAL DIVISION OF SOMERSET EAST ; FIELD-CÓRNËTCY No. 5, ZWAGERSHÓÊN.".to_string()
        ))
    );
}

#[test]
fn test_xls_unsupported_formula_function() {
    // Test that unsupported BIFF function ids are reported as formula parse
    // errors and do not panic while opening the workbook.
    // See pull request #646.
    let mut excel: Xls<_> = wb("unsupported_formula_function.xls");
    assert!(!excel.sheet_names().is_empty());
    let formula = excel.worksheet_formula("Sheet1").unwrap();
    assert_eq!(
        formula.get_value((0, 0)).map(|s| s.as_str()),
        Some("Unrecognised formula for cell (0, 0): IfTab(32931)")
    );
}

#[test]
fn test_xls_capitalized_book_stream() {
    // Test that capitalized WORKBOOK and BOOK stream names, which LibreOffice
    // accepts, are read. See issue #618.
    let _wb: Xls<_> = wb("capitalized_wbook_stream.xls");
}

#[test]
fn test_xlsx_inline_str_with_value() {
    // Test that extraneous <v> nodes are ignored for inlineStr cells.
    let mut wb: Xlsx<_> = wb("inlineStr_with_value.xlsx");
    let range = wb.worksheet_range_at(0).unwrap().unwrap();
    assert_eq!(range.get_value((0, 4)), Some(&String("ID".to_string())));
    assert_eq!(
        range.get_value((1, 4)),
        Some(&String("RQ11610".to_string()))
    );
    assert_eq!(range.get_value((1, 3)), Some(&String("1.".to_string())));
}

// Test that an inlineStr string containing CDATA is read. See issue #648.
#[test]
fn test_xlsx_inline_str_cdata() {
    let mut excel: Xlsx<_> = wb("inlineStr_cdata.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    range_eq!(
        range,
        [
            [
                String("Hello CDATA".to_string()),
                String("World".to_string()),
            ],
            [
                String("12345".to_string()),
                String("NormalText".to_string())
            ],
        ]
    );
}

#[test]
fn test_xlsx_cell_values_and_formulas_in_cdata() {
    // Test plain text, CDATA and mixed content in <v> and <f>. See issue #877.
    let mut excel: Xlsx<_> = wb("cell_cdata.xlsx");
    let values = excel.worksheet_range("Sheet1").unwrap();
    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    for row in 0..3 {
        assert_eq!(values.get_value((row, 0)), Some(&Float(42.0)));
        assert_eq!(values.get_value((row, 1)), Some(&Float(43.0)));
        assert_eq!(formulas.get_value((row, 1)).unwrap(), "A1+1");
    }
}

#[test]
fn test_xlsx_cell_with_ext_lst() {
    // Test that an <extLst> element in a cell is skipped and that the value and
    // formula of the cell are kept. See issue #906.
    let mut excel: Xlsx<_> = wb("cell_ext_lst.xlsx");
    let expected = [
        [Float(1.5), Float(10.0)],
        [String("shared".to_string()), Float(20.0)],
        [Float(30.0), Float(31.0)],
        [String("inline".to_string()), Float(40.0)],
        [Float(2.5), Float(50.0)],
    ];

    let values = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(values, expected);

    let formulas = excel.worksheet_formula("Sheet1").unwrap();
    range_eq!(formulas, [["B1+B2", "A3+1"]]);

    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();
    for value in expected.iter().flatten() {
        let (cell, _) = reader.next_cell_with_style_id().unwrap().unwrap();
        assert_eq!(&Data::from(cell.get_value().clone()), value);
    }
    drop(reader);

    let mut reader = excel.worksheet_cells_reader("Sheet1").unwrap();
    for (i, value) in expected.iter().flatten().enumerate() {
        let cell = reader.next_cell_with_formula().unwrap().unwrap();
        let formula = match i {
            4 => Some("B1+B2"),
            5 => Some("A3+1"),
            _ => None,
        };
        assert_eq!(&Data::from(cell.value), value);
        assert_eq!(cell.formula.as_deref(), formula);
    }
}

#[test]
fn test_xls_formula_date_format() {
    let mut wb: Xls<_> = wb("formula-date-format.xls");
    let range = wb.worksheet_range("Sheet1").unwrap();
    // This date is a literal:
    assert_eq!(
        range.get_value((0, 0)),
        Some(&DateTime(ExcelDateTime::new(
            41331.,
            ExcelDateTimeType::DateTime,
            true
        )))
    );
    // While this one is a formula result:
    assert_eq!(
        range.get_value((1, 0)),
        Some(&DateTime(ExcelDateTime::new(
            41332.,
            ExcelDateTimeType::DateTime,
            true
        )))
    );
}

#[test]
fn test_xlsx_richtext_after_plain() {
    // Ensure that richtext nodes are still parsed when the initial node is plain.
    let mut wb: Xlsx<_> = wb("richtext-after-plain.xlsx");
    let range = wb.worksheet_range("Sheet1").unwrap();
    assert_eq!(
        range.get_value((1, 0)),
        Some(&String("tvalrval1rval2".to_string()))
    );
}

#[test]
fn test_xlsx_nonstandard_ns_prefix() {
    // Check that non-standard namespace alias for relationships is accepted.
    // While typically "r:", it is "ns:" in this workbook.
    let mut wb: Xlsx<_> = wb("nonstandard-xml-ns-prefix.xlsx");
    let range = wb.worksheet_range_at(0).unwrap().unwrap();
    range_eq!(
        range,
        [
            [String("a".to_string()), String("b".to_string())],
            [Float(1.), Float(3.)],
            [Float(2.), Float(4.)]
        ]
    );
}

#[test]
fn test_xlsx_minimal_package() {
    // Should be able to open xlsx with different package layout.
    let mut wb: Xlsx<_> = wb("minimal_package.xlsx");
    let range = wb.worksheet_range("Sheet1").unwrap();
    assert_eq!(
        range.get_value((2, 0)),
        Some(&String("BKG_NUM".to_string()))
    );
}

#[test]
fn test_xlsx_renamed_workbook_part() {
    // The main part is `xl/workbook2.xml` with `xl/_rels/workbook2.xml.rels`,
    // as named by `_rels/.rels`, instead of the usual `workbook.xml`.
    let mut wb: Xlsx<_> = wb("renamed_workbook_part.xlsx");
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
    let range = wb.worksheet_range("Sheet1").unwrap();
    assert_eq!(range.get_value((0, 0)), Some(&String("name".to_string())));
    assert_eq!(range.get_value((0, 1)), Some(&Float(42.0)));
}

#[test]
fn test_xlsx_hyperlinks() {
    // Test that hyperlinks are read by sheet name and index with their target,
    // location, text and tooltip, and that Hyperlink::contains() works.
    use calamine::Hyperlink;

    let mut excel: Xlsx<_> = wb("hyperlinks.xlsx");

    let hyperlinks = excel
        .hyperlinks_by_sheet_name("Links")
        .expect("hyperlinks parse");

    let by_range = |row, col| {
        hyperlinks
            .iter()
            .find(|h| h.range == Dimensions::new((row, col), (row, col)))
            .unwrap_or_else(|| panic!("no hyperlink at ({row}, {col})"))
    };

    let a1 = by_range(0, 0);
    assert_eq!(
        a1.target.as_deref(),
        Some("https://github.com/tafia/calamine")
    );
    assert_eq!(a1.location, None);
    assert_eq!(a1.displayed_text, None);
    assert_eq!(a1.tooltip, None);

    let a2 = by_range(1, 0);
    assert_eq!(a2.target.as_deref(), Some("https://www.rust-lang.org/"));
    assert_eq!(a2.location, None);
    assert_eq!(
        a2.displayed_text.as_deref(),
        Some("Rust Programming Language")
    );
    assert_eq!(a2.tooltip.as_deref(), Some("Rust homepage"));

    let a3 = by_range(2, 0);
    assert_eq!(a3.target, None);
    assert_eq!(a3.location.as_deref(), Some("'Sheet2'!B5"));
    assert_eq!(a3.displayed_text.as_deref(), Some("Sheet2 B5"));
    assert_eq!(a3.tooltip, None);

    let b1_c2: &Hyperlink = hyperlinks
        .iter()
        .find(|h| h.range == Dimensions::new((0, 1), (1, 2)))
        .expect("range hyperlink missing");
    assert_eq!(b1_c2.target.as_deref(), Some("mailto:foo@example.com"));
    assert_eq!(b1_c2.tooltip.as_deref(), Some("Email Foo"));

    // External file:// links (local file / cell links).
    let a4 = by_range(3, 0);
    assert_eq!(a4.target.as_deref(), Some("file:///Book2.xlsx"));
    assert_eq!(a4.location, None);

    let a5 = by_range(4, 0);
    assert_eq!(a5.target.as_deref(), Some(r"file:///..\Sales\Book2.xlsx"));

    let a6 = by_range(5, 0);
    assert_eq!(a6.target.as_deref(), Some(r"file:///C:\Temp\Book1.xlsx"));

    // file:// links with an in-file anchor: the file is the `target` and the
    // part after `#` is carried in `location`.
    let a7 = by_range(6, 0);
    assert_eq!(a7.target.as_deref(), Some("file:///Book2.xlsx"));
    assert_eq!(a7.location.as_deref(), Some("Sheet1!A1"));

    let a8 = by_range(7, 0);
    assert_eq!(a8.target.as_deref(), Some("file:///Book2.xlsx"));
    assert_eq!(a8.location.as_deref(), Some("'Sales Data'!A1:G5"));

    // `Hyperlink::contains` — single-cell anchor.
    assert!(a1.contains(0, 0));
    assert!(!a1.contains(0, 1));
    assert!(!a1.contains(1, 0));

    // Range anchor B1:C2 should cover all four cells and nothing outside.
    assert!(b1_c2.contains(0, 1));
    assert!(b1_c2.contains(0, 2));
    assert!(b1_c2.contains(1, 1));
    assert!(b1_c2.contains(1, 2));
    assert!(!b1_c2.contains(0, 0));
    assert!(!b1_c2.contains(2, 1));
    assert!(!b1_c2.contains(0, 3));

    // Lookup a hyperlink for a specific cell.
    let at_b2 = hyperlinks.iter().find(|h| h.contains(1, 1));
    assert!(at_b2.is_some());
    let at_empty = hyperlinks.iter().find(|h| h.contains(8, 0));
    assert!(at_empty.is_none());

    let by_index = excel.hyperlinks_by_sheet_id(0).expect("hyperlinks parse");
    assert_eq!(by_index.len(), hyperlinks.len());

    let empty = excel.hyperlinks_by_sheet_name("Sheet2").expect("no error");
    assert!(empty.is_empty());

    assert!(matches!(
        excel.hyperlinks_by_sheet_name("NoSuchSheet"),
        Err(calamine::XlsxError::WorksheetNotFound(_))
    ));
}

#[test]
fn test_xlsx_hyperlinks_escaped_attributes() {
    // Test that escaped XML attributes in hyperlinks are unescaped.
    let mut excel: Xlsx<_> = wb("hyperlinks_escaped.xlsx");

    let hyperlinks = excel
        .hyperlinks_by_sheet_name("Links")
        .expect("hyperlinks parse");

    let by_range = |row, col| {
        hyperlinks
            .iter()
            .find(|h| h.range == Dimensions::new((row, col), (row, col)))
            .unwrap_or_else(|| panic!("no hyperlink at ({row}, {col})"))
    };

    assert_eq!(
        by_range(0, 0).target.as_deref(),
        Some("https://example.com/search?q=a&page=2")
    );

    let a2 = by_range(1, 0);
    assert_eq!(a2.tooltip.as_deref(), Some("Rust & Cargo"));
    assert_eq!(a2.displayed_text.as_deref(), Some("\"Rust\" <home> &amp;"));

    assert_eq!(by_range(2, 0).location.as_deref(), Some("'R&D'!B5"));
}

#[test]
fn test_xlsx_whitespace_trim_inline_str() {
    // Test that whitespace in inlineStr cells is trimmed unless
    // xml:space="preserve" is set.
    let mut excel: Xlsx<_> = wb("whitespace_trim.xlsx");
    let range = excel.worksheet_range("inlineStr").unwrap();

    // Row 1
    // A1: raw "<t>  trimmed value  </t>" → trimmed
    assert_eq!(
        range.get_value((0, 0)),
        Some(&String("trimmed value".to_string()))
    );
    // B1: raw "<t>\n\tvalue with tabs\n</t>" → trimmed
    assert_eq!(
        range.get_value((0, 1)),
        Some(&String("value with tabs".to_string()))
    );
    // C1: raw "<t xml:space="preserve"> \t\n</t>" → preserved as-is
    assert_eq!(range.get_value((0, 2)), Some(&String(" \t\n".to_string())));
    // D1: raw "<t>clean text</t>" → no change
    assert_eq!(
        range.get_value((0, 3)),
        Some(&String("clean text".to_string()))
    );

    // Row 2: multi-line text
    // A2: raw "<t>  line1\nline2  </t>" → trimmed (inner newline preserved)
    assert_eq!(
        range.get_value((1, 0)),
        Some(&String("line1\nline2".to_string()))
    );
    // B2: raw "<t xml:space="preserve">  line1\nline2  </t>" → preserved as-is
    assert_eq!(
        range.get_value((1, 1)),
        Some(&String("  line1\nline2  ".to_string()))
    );

    // Row 3: internal literal space between two character references must be
    // preserved (the parser emits the space as its own Text event).
    // A3: raw "<t>&#26085;&#26399; &#26102;&#38388;</t>" → "日期 时间"
    assert_eq!(
        range.get_value((2, 0)),
        Some(&String("日期 时间".to_string()))
    );
}

#[test]
fn test_xlsx_whitespace_trim_shared_strings() {
    // Test that whitespace in shared string cells is trimmed unless
    // xml:space="preserve" is set.
    let mut excel: Xlsx<_> = wb("whitespace_trim.xlsx");
    let range = excel.worksheet_range("SharedStrings").unwrap();

    // Row 1
    // idx 0: raw "<t>  trimmed value</t>" → trimmed
    assert_eq!(
        range.get_value((0, 0)),
        Some(&String("trimmed value".to_string()))
    );
    // idx 1: raw "<t xml:space="preserve">  preserved value  </t>" → preserved as-is
    assert_eq!(
        range.get_value((0, 1)),
        Some(&String("  preserved value  ".to_string()))
    );
    // idx 2: raw "<t> \t\n</t>" → trimmed to empty string
    assert_eq!(range.get_value((0, 2)), Some(&String("".to_string())));
    // idx 3: raw "<t>clean text</t>" → no change
    assert_eq!(
        range.get_value((0, 3)),
        Some(&String("clean text".to_string()))
    );

    // Row 2: multi-line text
    // idx 4: raw "<t>  line1\nline2  </t>" → trimmed (inner newline preserved)
    assert_eq!(
        range.get_value((1, 0)),
        Some(&String("line1\nline2".to_string()))
    );
    // idx 5: raw "<t xml:space="preserve">  line1\nline2  </t>" → preserved as-is
    assert_eq!(
        range.get_value((1, 1)),
        Some(&String("  line1\nline2  ".to_string()))
    );

    // Row 3: internal literal space between two character references must be
    // preserved (the parser emits the space as its own Text event).
    // idx 6: raw "<t>&#26085;&#26399; &#26102;&#38388;</t>" → "日期 时间"
    assert_eq!(
        range.get_value((2, 0)),
        Some(&String("日期 时间".to_string()))
    );
}

// An unmatched workbook-global record whose body is left unconsumed desyncs the
// BIFF12 record stream: the next `read_type()` misreads the record's size-varint
// bytes as the next record id. Both fixtures hold a single "Sheet1" worksheet
// preceded by such a record; without consuming its body the sheet is either lost
// or the reader panics. See issue #666.
#[test]
fn test_xlsb_unmatched_workbook_record_does_not_lose_sheet() {
    // The unmatched record's body size varint starts with `0x90`, which the
    // desynced reader misreads as `BrtEndBundleShs` and stops before any sheet.
    let xlsb: Xlsb<_> = wb("unmatched_workbook_record_does_not_lose_sheet.xlsb");
    assert_eq!(xlsb.sheet_names(), vec!["Sheet1".to_string()]);
}

#[test]
fn test_xlsb_unmatched_workbook_record_does_not_panic() {
    // The unmatched record's body size varint starts with `0x9C`, which the
    // desynced reader misreads as `BrtBundleSh` and decodes from an empty buffer.
    let xlsb: Xlsb<_> = wb("unmatched_workbook_record_does_not_panic.xlsb");
    assert_eq!(xlsb.sheet_names(), vec!["Sheet1".to_string()]);
}

#[test]
fn test_xls_too_small() {
    // Test that a file too small to be a compound file returns a Cfb error.
    let path = test_path("too_small.xls");
    let res: Result<Xls<_>, _> = open_workbook(&path);
    match res {
        // The cfb crate rejects the undersized container up front.
        Err(calamine::XlsError::Cfb(e)) if e.to_string().contains("too small") => {}
        Err(e) => panic!("Is expected to return an undersized CFB error: {e}"),
        Ok(_) => panic!("Is expected to return an undersized CFB error"),
    }
}

// Test that an xlsx file with strict ISO/IEC 29500 relationship paths opens.
// See issue #680.
#[test]
fn test_xlsx_strict_iso_paths() {
    let _: Xlsx<_> = wb("strict_iso_paths.xlsx");
}

#[test]
fn test_xlsx_workbook_properties() {
    let mut excel: Xlsx<_> = wb("workbook_properties.xlsx");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(props.creator.as_deref(), Some("Test Creator"));
    assert_eq!(props.last_modified_by.as_deref(), Some("Last Modifier"));
    assert_eq!(props.created.as_deref(), Some("2024-01-15T08:30:00Z"));
    assert_eq!(props.modified.as_deref(), Some("2024-06-20T14:22:00Z"));
    assert_eq!(props.title.as_deref(), Some("Workbook Title"));
    assert_eq!(props.subject.as_deref(), Some("Test Subject"));
    assert_eq!(props.description.as_deref(), Some("A test workbook"));
    assert_eq!(props.keywords.as_deref(), Some("test, calamine"));
    assert_eq!(props.category.as_deref(), Some("Testing"));
    assert_eq!(props.content_status.as_deref(), Some("Draft"));
    assert_eq!(props.revision.as_deref(), Some("3"));
    assert_eq!(props.version.as_deref(), Some("1.2"));
    assert_eq!(props.application.as_deref(), Some("Microsoft Excel"));
    assert_eq!(props.app_version.as_deref(), Some("16.0300"));
    assert_eq!(props.company.as_deref(), Some("Contoso & Co"));
    assert_eq!(props.template.as_deref(), Some("Book.xltx"));
    assert_eq!(props.manager.as_deref(), Some("Jane Doe"));
    assert_eq!(props.custom_properties["Department"], "Finance");
    assert_eq!(props.custom_properties["Reviewed"], "true");
}

#[test]
fn test_xlsx_workbook_properties_missing() {
    let mut excel: Xlsx<_> = wb("workbook_properties_missing.xlsx");
    let props = excel.workbook_properties().expect("workbook properties");

    assert!(props.creator.is_none());
    assert!(props.last_modified_by.is_none());
    assert!(props.application.is_none());
    assert!(props.company.is_none());
}

#[test]
fn test_xlsx_custom_properties() {
    let mut excel: Xlsx<_> = wb("workbook_custom_properties.xlsx");
    let props = excel.workbook_properties().expect("workbook properties");
    let custom = &props.custom_properties;

    assert_eq!(custom.len(), 6);
    assert_eq!(custom["MyInt"], "4");
    assert_eq!(custom["MyFloat"], "2.5");
    assert_eq!(custom["MyBool"], "true");
    assert_eq!(custom["MyDateTime"], "2020-08-24T20:19:22Z");
    assert_eq!(custom["MyString"], "hello");
    assert_eq!(custom["MyLink"], "");
}

#[test]
fn test_xlsb_custom_properties() {
    let mut excel: Xlsb<_> = wb("formula_values.xlsb");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(props.custom_properties["FileName"], "");
}

#[test]
fn test_ods_workbook_properties() {
    let excel: Ods<_> = wb("workbook_properties.ods");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(props.creator.as_deref(), Some("Test Creator"));
    assert_eq!(props.last_modified_by.as_deref(), Some("Last Modifier"));
    assert_eq!(props.created.as_deref(), Some("2024-01-15T08:30:00"));
    assert_eq!(
        props.modified.as_deref(),
        Some("2024-06-20T14:22:00.123456789")
    );
    assert_eq!(props.title.as_deref(), Some("Workbook Title"));
    assert_eq!(props.subject.as_deref(), Some("Test Subject"));
    assert_eq!(props.description.as_deref(), Some("A test workbook"));
    assert_eq!(props.keywords.as_deref(), Some("test, calamine"));
    assert_eq!(props.revision.as_deref(), Some("3"));
    assert!(props
        .application
        .as_deref()
        .unwrap()
        .starts_with("LibreOffice/24.2"));
    assert!(props.company.is_none());
    assert!(props.manager.is_none());
    assert_eq!(props.custom_properties.len(), 2);
    assert_eq!(props.custom_properties["Department"], "Finance & Ops");
    assert_eq!(props.custom_properties["Reviewed"], "true");
}

#[test]
fn test_ods_workbook_properties_auto() {
    let mut excel = open_workbook_auto(test_path("issues.ods")).unwrap();
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(
        props.creator.as_deref(),
        Some("Johann Tuffe (jtuffe010814)")
    );
    assert_eq!(props.created.as_deref(), Some("2016-10-18T10:19:50Z"));
    assert!(props.custom_properties.is_empty());
}

#[test]
fn test_xls_workbook_properties() {
    let mut excel: Xls<_> = wb("issues.xls");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(
        props.creator.as_deref(),
        Some("Johann Tuffe (jtuffe010814)")
    );
    assert_eq!(
        props.last_modified_by.as_deref(),
        Some("Johann Tuffe (jtuffe010814)")
    );
    assert_eq!(props.created.as_deref(), Some("2016-10-18T10:19:50Z"));
    assert_eq!(props.modified.as_deref(), Some("2017-04-19T06:56:48Z"));
    assert_eq!(props.application.as_deref(), Some("Microsoft Excel"));
    assert_eq!(props.app_version.as_deref(), Some("16.0000"));
    assert_eq!(props.company.as_deref(), Some("SOCIETE GENERALE"));
    assert!(props.title.is_none());
    assert!(props.custom_properties.is_empty());
}

#[test]
fn test_xls_workbook_properties_code_page() {
    // The author name is stored in the Windows-1251 (Cyrillic) code page.
    let mut excel: Xls<_> = wb("any_sheets.xls");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(props.creator.as_deref(), Some("Алена"));
    // An empty company name is returned as `None`.
    assert!(props.company.is_none());
}

#[test]
fn test_xls_custom_properties() {
    let mut excel: Xls<_> = wb("incorrect_sst_unique_count.xls");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(props.company.as_deref(), Some("Department of Health"));
    assert_eq!(props.custom_properties.len(), 8);
    assert_eq!(
        props.custom_properties["ContentTypeId"],
        "0x0101007B3BB9CF23C28F40815860AD19EBF8D8"
    );
    assert_eq!(props.custom_properties["Review Date"], "");
}

#[test]
fn test_xls_workbook_properties_auto() {
    let mut excel = open_workbook_auto(test_path("repeated_reads_are_consistent.xls")).unwrap();
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(props.creator.as_deref(), Some("微软用户"));
    assert_eq!(props.last_modified_by.as_deref(), Some("NTKO"));
    assert_eq!(
        props.custom_properties["KSOProductBuildVer"],
        "2052-10.1.0.7698"
    );
}

#[test]
fn test_xls_workbook_properties_missing() {
    // A file without document property streams.
    let mut excel: Xls<_> = wb("merged_regions_memory_allocation.xls");
    let props = excel.workbook_properties().expect("workbook properties");

    assert!(props.creator.is_none());
    assert!(props.created.is_none());
    assert!(props.custom_properties.is_empty());
}

#[test]
fn test_xlsb_workbook_properties() {
    let mut excel: Xlsb<_> = wb("issues.xlsb");
    let props = excel.workbook_properties().expect("workbook properties");

    assert_eq!(
        props.creator.as_deref(),
        Some("Johann Tuffe (jtuffe010814)")
    );
    assert_eq!(
        props.last_modified_by.as_deref(),
        Some("Johann Tuffe (jtuffe010814)")
    );
    assert_eq!(props.application.as_deref(), Some("Microsoft Excel"));
    assert_eq!(props.app_version.as_deref(), Some("16.0300"));
    assert_eq!(props.company.as_deref(), Some("SOCIETE GENERALE"));
}

#[test]
fn test_xls_empty_string() {
    // Test that empty strings are retained and not converted to None.
    // See issue #678.
    let mut wb: Xls<_> = wb("empty-string.xls");
    let range = wb.worksheet_range("Sheet1").unwrap();
    assert_eq!(range.get_value((0, 0)), Some(&String("".to_string())));
}

#[test]
fn test_xls_formula_columns_beyond_z() {
    // Test that formula column references at and after column AA (index 26) are
    // rendered correctly, which exercises the column-name rendering and the
    // BIFF8 PtgArea column masking.
    let mut wb: Xls<_> = wb("xls_formula_columns_beyond_z.xls");
    let formula = wb.worksheet_formula("Sheet1").unwrap();
    let mut rows = formula.rows();
    assert_eq!(rows.next(), Some(&["SUM(AA1:AA3)".to_owned()][..]));
    assert_eq!(rows.next(), Some(&["AA1+AB1".to_owned()][..]));
    assert_eq!(rows.next(), None);
}

#[test]
fn test_xls_embedded_cross_sheet_chart_does_not_leak_cells() {
    // Test that the cached series values (Data!A1:B8) of the chart on "Report",
    // a nested substream, do not leak into the hosting sheet.
    let mut excel: Xls<_> = wb("xls_cross_sheet_chart.xls");
    let range = excel.worksheet_range("Report").unwrap();

    assert_eq!(
        range.get((0, 0)),
        Some(&Data::String("HEADER TEXT A1".to_string())),
        "A1 was overwritten by the embedded chart's cached series"
    );
    assert_eq!(
        range.get((5, 0)),
        Some(&Data::String("LABEL A6".to_string()))
    );
    assert_eq!(
        range.get((5, 2)),
        Some(&Data::String("VALUE C6".to_string()))
    );
}

// Test that an xls file with a 16 byte DIMENSIONS record instead of 14 bytes is
// read. The file is from the govdocs1 corpus, via the Apache POI test files.
// See issue #577.
#[test]
fn test_xls_dimensions_16_bytes() {
    let mut excel: Xls<_> = wb("dimensions_16_bytes.xls");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(range.used_cells().count(), 232);
    assert_eq!(range.get_value((11, 1)), Some(&Float(167943.0)));
    assert_eq!(range.get_value((35, 0)), Some(&String("TOTAL".to_string())));
}

#[test]
fn test_xls_forged_dimensions() {
    // Test that an xls sheet with a forged DIMENSIONS record opens and returns
    // its cell. See issue #806.
    let mut excel: Xls<_> = wb("forged_dimensions.xls");
    let range = excel.worksheet_range("Sheet1").unwrap();
    range_eq!(range, [[Bool(true)]]);
}

// Test that huge FAT and DIFAT sector counts in a CFB header return an error
// instead of being used as allocation sizes and aborting the process. See
// issue #714.
#[test]
fn test_xls_cfb_huge_sector_counts() {
    let result = open_workbook::<Xls<_>, _>(test_path("cfb_huge_sector_counts.xls"));
    assert!(matches!(result, Err(XlsError::Cfb(_))));
}

// Test that boolean cells accept 0, 1, false and true, case-insensitively, and
// that any other value is reported as an error instead of being decoded as
// true. See issue #724.
#[test]
fn test_xlsx_bool_cell_values() {
    let mut excel: Xlsx<_> = wb("bool_cell_values.xlsx");

    // Reading the range fails on the first invalid boolean, "00" in cell G1.
    let result = excel.worksheet_range("Sheet1");
    assert!(matches!(
        result,
        Err(calamine::XlsxError::Unrecognized { typ: "boolean cell value", ref val }) if val == "00"
    ));

    // The valid cells before it decode correctly.
    let mut cells = excel.worksheet_cells_reader("Sheet1").unwrap();

    for (col, expected) in [false, true, false, true, false, true].iter().enumerate() {
        let cell = cells.next_cell().unwrap().unwrap();
        assert_eq!(cell.get_position(), (0, col as u32));
        assert_eq!(*cell.get_value(), DataRef::Bool(*expected));
    }

    assert!(matches!(
        cells.next_cell(),
        Err(calamine::XlsxError::Unrecognized { .. })
    ));
}

// ============================================================================
// Worksheet cell style tests.
// ============================================================================

#[test]
fn test_xlsx_all_styles() {
    // Test that fonts, borders, fills, alignment and number formats are read
    // from the styles fixture.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let values = xlsx.worksheet_range("Sheet 1").unwrap();
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();
    let get_font = |row: u32, col: u32| {
        styles
            .get((row, col))
            .unwrap()
            .font
            .as_ref()
            .unwrap()
            .clone()
    };

    // Assert that the text is bold.
    let a1 = get_font(0, 0);
    assert!(a1.is_bold());

    // Assert top border.
    let a1_style = styles.get((0, 0)).unwrap();
    assert_eq!(
        a1_style.borders.as_ref().unwrap().top.style,
        BorderStyle::Thin
    );

    // Assert that the text is italic.
    let a2 = get_font(1, 0);
    assert!(a2.is_italic());

    // Assert that the text is underlined.
    let a3 = get_font(2, 0);
    assert!(a3.has_underline());

    // Assert that the text is strikethrough.
    let a4 = get_font(3, 0);
    assert!(a4.has_strikethrough());

    // Assert that the color is red.
    let a5 = get_font(4, 0);
    assert_eq!(a5.color, Some(Color::new(255, 255, 0, 0)));

    // Assert that the foreground color is yellow.
    let a6 = styles.get((5, 0)).unwrap().fill.as_ref().unwrap();
    assert_eq!(a6.foreground_color, Some(Color::new(255, 255, 255, 0)));

    // Assert that text is horizontally centered.
    let a7 = styles.get((6, 0)).unwrap().alignment.as_ref().unwrap();
    assert_eq!(a7.horizontal, HorizontalAlignment::Center);

    // Assert that text is vertically centered.
    let a8 = styles.get((7, 0)).unwrap().alignment.as_ref().unwrap();
    assert_eq!(a8.vertical, VerticalAlignment::Center);

    // Assert that text is wrapped.
    let a9 = styles.get((8, 0)).unwrap().alignment.as_ref().unwrap();
    assert!(a9.wrap_text);

    // Assert that 1000000 is formatted as 1,000,000.
    let a10 = styles.get((9, 0)).unwrap().number_format.as_ref().unwrap();
    assert_eq!(a10.format_code, "#,##0");

    // Assert that 100 is formatted as $100.00. The format code is stored,
    // and returned, with its escape characters.
    let a11 = styles.get((10, 0)).unwrap().number_format.as_ref().unwrap();
    assert_eq!(a11.format_code, r"\$0.00");

    // Assert that 0.5% is formatted as 0.5% and that the value is 0.005.
    let a12 = styles.get((11, 0)).unwrap().number_format.as_ref().unwrap();
    assert_eq!(a12.format_code, "0.0%");
    assert_eq!(values.get((11, 0)).unwrap(), &Float(0.005));

    // Assert that 1000000 is formatted as 1.00E+06.
    let a13 = styles.get((12, 0)).unwrap().number_format.as_ref().unwrap();
    assert_eq!(a13.format_code, "0.00E+00");
    assert_eq!(values.get((12, 0)).unwrap(), &Float(1000000.0));

    // Assert that 7/21/2025 1:09:31 PM is formatted as 2005-07-21 13:09:31.
    let a14 = styles.get((13, 0)).unwrap().number_format.as_ref().unwrap();
    assert_eq!(a14.format_code, r"yyyy\-mm\-dd\ hh:mm:ss");
    assert_eq!(
        values.get((13, 0)).unwrap(),
        &DateTime(ExcelDateTime::new(
            45859.54827546296,
            ExcelDateTimeType::DateTime,
            false,
        ))
    );
}

#[test]
fn test_xlsx_builtin_currency_formats() {
    // Test that the built-in currency formats 5 to 8 return their format codes
    // when the file doesn't define them, as XlsxWriter and openpyxl write them.
    let mut xlsx: Xlsx<_> = wb("builtin_currency_formats.xlsx");
    let styles = xlsx.worksheet_style("Sheet1").unwrap();

    let expected = [
        (0, 5, "\"$\"#,##0_);\\(\"$\"#,##0\\)"),
        (1, 6, "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)"),
        (2, 7, "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)"),
        (3, 8, "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)"),
    ];
    for (row, id, code) in expected {
        let format = styles
            .get((row, 0))
            .unwrap()
            .number_format
            .as_ref()
            .unwrap();
        assert_eq!(format.format_id, Some(id));
        assert_eq!(format.format_code, code);
    }
}

#[test]
fn test_xlsx_general_format_names() {
    // Test that numbers whose format uses the Chinese, Japanese or Korean name
    // of the General format are read as floats, not dates.
    let mut xlsx: Xlsx<_> = wb("general_format_names.xlsx");
    let range = xlsx.worksheet_range("Sheet").unwrap();

    let formats = [
        "G/通用格式",
        "G/標準",
        "G/표준",
        "[DBNum2][$-804]G/通用格式",
        "G/通用格式\"元\"",
        "G/通用格式;-G/通用格式",
    ];
    for (row, format) in formats.iter().enumerate() {
        let row = row as u32;
        assert_eq!(
            range.get_value((row, 0)),
            Some(&String((*format).to_string()))
        );
        assert_eq!(range.get_value((row, 1)), Some(&Float(1234.5)));
    }

    // A format with the `g` era name is still a date.
    assert!(range.get_value((6, 1)).unwrap().is_datetime());
}

#[test]
fn test_xlsx_worksheet_style_iter() {
    // Test that the style range can be iterated and the styles accessed.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    // Verify that we can iterate through styles and access properties.
    let mut style_count = 0;
    let mut found_a1 = false;
    for (row, col, style) in styles.cells() {
        style_count += 1;
        if row == 0 && col == 0 {
            // A1 should be bold.
            assert!(style.font.as_ref().unwrap().is_bold());
            found_a1 = true;
        }
    }
    assert!(style_count > 0, "Should have found at least one style");
    assert!(found_a1, "Should have found A1");
}

#[test]
fn test_xlsx_underline_parsing() {
    // Test that a self-closing <u/> element is read as a single underline.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    // Test that A3 has an underline (self-closing <u/> element).
    let a3 = styles.get((2, 0)).unwrap().font.as_ref().unwrap();
    assert!(a3.has_underline());
    assert_eq!(a3.underline, UnderlineStyle::Single);
}

#[test]
fn test_xlsx_color_construction() {
    // Test that Color values are constructed from RGB and ARGB components.
    let rgb = Color::rgb(255, 0, 0);
    assert_eq!(rgb.red, 255);
    assert_eq!(rgb.green, 0);
    assert_eq!(rgb.blue, 0);
    assert_eq!(rgb.alpha, 255);

    let argb = Color::new(128, 255, 0, 0);
    assert_eq!(argb.alpha, 128);
    assert_eq!(argb.red, 255);

    // An RGB color is an ARGB color with full opacity.
    assert_eq!(Color::rgb(255, 0, 0), Color::new(255, 255, 0, 0));

    assert!(Color::rgb(0, 0, 0).is_black());
    assert!(Color::rgb(255, 255, 255).is_white());
    assert!(!Color::rgb(1, 0, 0).is_black());
}

#[test]
fn test_xlsx_border_colors() {
    // Test that thin and dashed borders with colors are read.
    let mut xlsx: Xlsx<_> = wb("borders.xlsx");
    let styles = xlsx.worksheet_style("Sheet1").unwrap();

    let mut found_thin_with_color = false;
    let mut found_dashed_with_color = false;

    // Test the first few rows to find different border styles with colors.
    for row in 0..5 {
        for col in 0..5 {
            if let Some(style) = styles.get((row, col)) {
                if let Some(borders) = &style.borders {
                    // Check each border side for styles and colors.
                    for border in [&borders.left, &borders.right, &borders.top, &borders.bottom] {
                        if let Some(color) = border.color {
                            if border.style == BorderStyle::None {
                                continue;
                            }
                            match border.style {
                                BorderStyle::Thin => {
                                    found_thin_with_color = true;
                                }
                                BorderStyle::Dashed => {
                                    found_dashed_with_color = true;
                                }
                                _ => {}
                            }

                            // Verify the color is red as expected.
                            assert_eq!(color.red, 255, "Expected red color component to be 255");
                            assert_eq!(color.green, 0, "Expected green color component to be 0");
                            assert_eq!(color.blue, 0, "Expected blue color component to be 0");
                        }
                    }
                }
            }
        }
    }

    // Verify we found both types of borders with colors.
    assert!(
        found_thin_with_color,
        "Expected to find at least one thin border with color"
    );
    assert!(
        found_dashed_with_color,
        "Expected to find at least one dashed border with color"
    );
}

#[test]
fn test_xlsx_problematic_formats() {
    // Test that a file with problematic formats is read with a white font and
    // non-empty number format codes.
    let mut xlsx: Xlsx<_> = wb("problematic_formats.xlsx");
    let range = xlsx.worksheet_range("Sheet1").unwrap();
    let styles = xlsx.worksheet_style("Sheet1").unwrap();

    // Check cell A1 (0,0) - should have white font.
    let a1_style = styles
        .get((0, 0))
        .expect("A1 should have style information");
    let a1_font = a1_style
        .font
        .as_ref()
        .expect("A1 should have font information");

    // Check font color - should be white.
    if let Some(color) = a1_font.color {
        assert!(
            color.is_white(),
            "A1 font color should be white, got RGB({}, {}, {})",
            color.red,
            color.green,
            color.blue
        );
    }

    // Check cell A2 (1,0) - verify it has style information.
    let a2_style = styles
        .get((1, 0))
        .expect("A2 should have style information");

    // A2 should have number format information or use the default.
    if let Some(number_format) = &a2_style.number_format {
        assert!(
            !number_format.format_code.is_empty(),
            "Number format code should not be empty"
        );
    }

    // Verify cell values exist.
    assert!(range.get((0, 0)).is_some(), "A1 should have a value");
    assert!(range.get((1, 0)).is_some(), "A2 should have a value");
}

#[test]
fn test_xlsx_color_parsing_with_styles() {
    // Test that font colors are read when looking up styles by absolute
    // position from the value range.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");

    // Test that we can read styles and colors from the styles.xlsx file.
    let range = xlsx.worksheet_range("Sheet 1").unwrap();
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    let mut cells_with_styles = 0;
    let mut cells_with_font_colors = 0;

    // Iterate through the value cells and look up the style of each one. The
    // value range and the style range can start at different cells, so the
    // positions from `cells()`, which are relative to the start of the value
    // range, are converted to absolute positions for the style lookup.
    let (first_row, first_col) = range.start().unwrap();
    for (row, col, _cell) in range.cells() {
        let position = (first_row + row as u32, first_col + col as u32);
        if let Some(style) = styles.get(position) {
            cells_with_styles += 1;

            if let Some(font) = &style.font {
                if let Some(color) = font.color {
                    cells_with_font_colors += 1;

                    if position == (4, 0) {
                        // A5 should have red font color.
                        assert_eq!(color.red, 255, "A5 should have red font");
                        assert_eq!(color.green, 0, "A5 should have red font");
                        assert_eq!(color.blue, 0, "A5 should have red font");
                    }
                }
            }
        }
    }

    // Verify we found some styled cells.
    assert!(
        cells_with_styles > 0,
        "Should find at least some cells with styles"
    );

    // Verify color parsing is working.
    assert!(
        cells_with_font_colors > 0,
        "Should find at least some cells with font colors"
    );
}

#[test]
fn test_xlsx_style_range_bounding_box() {
    // Test that the style range iterator visits every cell in the bounding box
    // exactly once with absolute positions.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    // The iterator visits every cell in the bounding box exactly once, with
    // absolute positions.
    let (start, end) = (styles.start().unwrap(), styles.end().unwrap());
    let mut cell_count = 0;
    for (row, col, _style) in styles.cells() {
        cell_count += 1;
        assert!(row >= start.0 && row <= end.0);
        assert!(col >= start.1 && col <= end.1);
    }
    assert_eq!(cell_count, styles.width() * styles.height());
}

#[test]
fn test_xlsx_theme_color_with_tint() {
    // Test that a theme color with a tint is resolved. EMSI_JobChange_UK.xlsx
    // uses theme="2" tint="-0.0999..." for the header fill. The file's theme
    // has lt2 = EEECE1, and Excel shows the tinted color
    // ("Tan, Background 2, Darker 10%") as DDD9C4. The tint applies to the HSL
    // luminance so the color keeps its tan hue.
    let mut xlsx: Xlsx<_> = wb("EMSI_JobChange_UK.xlsx");
    let styles = xlsx.worksheet_style("1 digit").unwrap();

    // Row 0 is the header row; check cell A1 (0, 0).
    let header_style = styles.get((0, 0)).expect("Header cell should have style");
    let fill = header_style.fill.as_ref().expect("Header should have fill");
    let color = fill.get_color().expect("Header fill should have a color");

    // Allow a difference of one per channel for rounding.
    let expected = Color::rgb(0xDD, 0xD9, 0xC4);
    assert!(
        color.red.abs_diff(expected.red) <= 1
            && color.green.abs_diff(expected.green) <= 1
            && color.blue.abs_diff(expected.blue) <= 1,
        "Header fill should be {expected}, got {color}"
    );
}

#[test]
fn test_xlsx_worksheet_style_positions_are_absolute() {
    // Test that style lookups use absolute worksheet positions. The cells in
    // borders.xlsx start at A2 and have styles but no values, so the style
    // range starts at (1, 0) while the value range is empty. A2 is therefore
    // at (1, 0) rather than at (0, 0) relative to the start of the style range.
    let mut xlsx: Xlsx<_> = wb("borders.xlsx");
    let range = xlsx.worksheet_range("Sheet1").unwrap();
    let styles = xlsx.worksheet_style("Sheet1").unwrap();

    assert!(range.is_empty());
    assert_eq!(styles.start(), Some((1, 0)));
    assert_eq!(styles.end(), Some((4, 4)));

    assert!(styles.get((0, 0)).is_none());
    assert!(styles.get((1, 0)).unwrap().borders.is_some());

    let first = styles.cells().next().map(|(row, col, _)| (row, col));
    assert_eq!(first, Some((1, 0)));
}

#[test]
fn test_xlsx_theme_colors_read_from_file() {
    // Test that theme colors are read from the file. EMSI_JobChange_UK.xlsx has
    // the Office 2007 theme:
    //   dk1=000000, lt1=FFFFFF, dk2=1F497D, lt2=EEECE1
    // After Excel's index swap: theme 0=lt1, 1=dk1, 2=lt2, 3=dk2.
    let mut xlsx: Xlsx<_> = wb("EMSI_JobChange_UK.xlsx");
    let styles = xlsx.worksheet_style("1 digit").unwrap();

    // The data rows use theme="1" (dk1 = black) for the font color.
    let data_style = styles.get((1, 0)).expect("Data cell should have style");
    assert!(data_style.font.is_some(), "Data cell should have font info");
}

#[test]
fn test_xlsx_sys_color_parsing_prefers_last_clr() {
    // Test that sysClr elements resolve to lastClr rather than the system name
    // in val. problematic_formats.xlsx has sysClr elements like:
    //   <a:sysClr val="windowText" lastClr="000000"/>
    //   <a:sysClr val="window" lastClr="FFFFFF"/>
    let mut xlsx: Xlsx<_> = wb("problematic_formats.xlsx");
    let styles = xlsx.worksheet_style("Sheet1").unwrap();

    let a1_style = styles.get((0, 0)).expect("A1 should have style");
    let font = a1_style.font.as_ref().expect("A1 should have font");

    // Font uses theme="0" which should resolve to lt1 = FFFFFF (white) via
    // the sysClr lastClr attribute.
    if let Some(color) = font.color {
        assert!(
            color.is_white(),
            "A1 font color should be white (from sysClr lastClr), got RGB({}, {}, {})",
            color.red,
            color.green,
            color.blue
        );
    }
}

#[test]
fn test_xlsx_tint_darkening() {
    // Test that a negative tint darkens a color. EMSI_JobChange_UK.xlsx border
    // colors use theme="0" tint="-0.2499...". Theme 0 = lt1 = FFFFFF
    // (255, 255, 255). With tint -0.25 the luminance is reduced by a quarter,
    // giving the grey BFBFBF (191, 191, 191).
    let mut xlsx: Xlsx<_> = wb("EMSI_JobChange_UK.xlsx");
    let styles = xlsx.worksheet_style("1 digit").unwrap();

    // Check a data cell with tinted border colors.
    let data_style = styles.get((1, 0)).expect("Data cell should have style");
    let borders = data_style
        .borders
        .as_ref()
        .expect("Data cell should have borders");
    assert!(borders.top.is_visible());
    assert_eq!(borders.top.color, Some(Color::rgb(191, 191, 191)));
}

#[test]
fn test_xlsx_font_parsing_self_closing_elements() {
    // Test that self-closing font elements like <b/> and <sz val="11"/>, the
    // most common form in real Excel files, are parsed.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    // A1 should have bold font from a self-closing <b/>.
    let a1_style = styles.get((0, 0)).expect("A1 should have a style");
    let a1_font = a1_style.font.as_ref().expect("A1 should have font info");
    assert!(a1_font.is_bold(), "A1 should be bold");
}

#[test]
fn test_xlsx_fill_parsing_self_closing_elements() {
    // Test that self-closing fill elements like <fgColor rgb="..."/> are
    // parsed.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    let mut found_fill = false;
    for (_row, _col, style) in styles.cells() {
        if let Some(fill) = &style.fill {
            if fill.is_visible() {
                found_fill = true;
                break;
            }
        }
    }
    assert!(found_fill, "Should find at least one visible fill");
}

#[test]
fn test_xlsx_border_parsing_self_closing_elements() {
    // Test that self-closing border sides like <left style="thin"/> with no
    // child <color> element are parsed.
    let mut xlsx: Xlsx<_> = wb("borders.xlsx");
    let styles = xlsx.worksheet_style("Sheet1").unwrap();

    let mut found_border = false;
    for (_row, _col, style) in styles.cells() {
        if let Some(borders) = &style.borders {
            if borders.left.is_visible()
                || borders.right.is_visible()
                || borders.top.is_visible()
                || borders.bottom.is_visible()
            {
                found_border = true;
                break;
            }
        }
    }
    assert!(found_border, "Should find at least one visible border");
}

#[test]
fn test_xlsx_text_rotation_variants() {
    // Test that the TextRotation variants are distinct, so that
    // textRotation=255 is parsed as Stacked rather than Degrees(255).
    let stacked = TextRotation::Stacked;
    let degrees = TextRotation::Degrees(90);
    let none = TextRotation::None;

    assert_ne!(stacked, degrees);
    assert_ne!(stacked, none);
    assert_ne!(degrees, none);
}

#[test]
fn test_xlsx_style_parsing_with_protection() {
    // Test that protection properties are parsed from a real file.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    // Verify we can access protection properties without panic.
    for (_row, _col, style) in styles.cells() {
        if let Some(protection) = &style.protection {
            let _ = protection.locked;
            let _ = protection.hidden;
        }
    }
}

#[test]
fn test_xlsx_style_alignment_parsing() {
    // Test that alignment properties are parsed from a real file.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let styles = xlsx.worksheet_style("Sheet 1").unwrap();

    let mut found_alignment = false;
    for (_row, _col, style) in styles.cells() {
        if let Some(alignment) = &style.alignment {
            let _ = alignment.horizontal;
            let _ = alignment.vertical;
            let _ = alignment.text_rotation;
            let _ = alignment.wrap_text;
            let _ = alignment.indent;
            let _ = alignment.shrink_to_fit;
            found_alignment = true;
        }
    }
    assert!(
        found_alignment,
        "Should find at least one cell with alignment"
    );
}

#[test]
fn test_xlsx_worksheet_style_nonexistent_sheet() {
    // Test that worksheet_style() returns an error for an unknown sheet name.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");
    let result = xlsx.worksheet_style("nonexistent_sheet_name");
    assert!(
        result.is_err(),
        "Should return error for nonexistent sheet name"
    );
}

#[test]
fn test_xls_worksheet_style_default_trait_impl() {
    // Test that formats without style support return an empty StyleRange from
    // the Reader trait's default implementation.
    let mut xls: Xls<_> = wb("any_sheets.xls");
    let styles = xls.worksheet_style("Visible").unwrap();
    assert!(styles.is_empty());
    assert_eq!(styles.start(), None);
    assert_eq!(styles.cells().count(), 0);
}

#[test]
fn test_xlsx_worksheet_style_auto_forwarding() {
    // Test that Sheets (open_workbook_auto) forwards worksheet_style() to the
    // inner reader, so an xlsx opened via the auto API reaches the real
    // implementation rather than the trait default.
    let mut workbook = open_workbook_auto(test_path("styles.xlsx")).unwrap();
    let styles = workbook.worksheet_style("Sheet 1").unwrap();
    assert!(!styles.is_empty());
    assert!(styles.get((0, 0)).unwrap().font.as_ref().unwrap().is_bold());
}

#[test]
fn test_xlsx_next_cell_with_style_id() {
    // Test that cell values and style ids are streamed in a single pass and
    // match the bulk range values.
    let mut xlsx: Xlsx<_> = wb("styles.xlsx");

    // Stream cell values and style ids in a single pass.
    let mut cells = Vec::new();
    let mut reader = xlsx.worksheet_cells_reader("Sheet 1").unwrap();
    while let Some((cell, style_id)) = reader.next_cell_with_style_id().unwrap() {
        // The style id resolves against the workbook palette in the same pass.
        let is_bold = reader.styles()[style_id]
            .font
            .as_ref()
            .is_some_and(|font| font.is_bold());
        let value: Data = cell.get_value().clone().into();
        cells.push((cell.get_position(), value, style_id, is_bold));
    }
    drop(reader);

    // Every cell in the fixture has an explicit (non-default) style.
    assert_eq!(cells.len(), 14);
    assert!(cells.iter().all(|&(_, _, id, _)| id > 0));

    // A1 is bold; A2 is italic, not bold.
    assert_eq!(cells[0].0, (0, 0));
    assert!(cells[0].3);
    assert!(!cells[1].3);

    // The streamed values match the bulk worksheet_range() values.
    let range = xlsx.worksheet_range("Sheet 1").unwrap();
    for (pos, value, _, _) in &cells {
        assert_eq!(range.get_value((pos.0, pos.1)).unwrap(), value);
    }
}

#[test]
fn test_xlsb_truncated_name_record() {
    // Test that a Record type written in 3 bytes is read as a 1-byte BrtName record.
    // See issue #760.
    let path = test_path("truncated_name_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized { .. })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_nested_formula_depth() {
    // Test that a defined name whose formula nests PtgMemFunc subexpressions
    // as deeply as the format allows returns an error instead of overflowing
    // the stack. See issue #847.
    let path = test_path("nested_formula_depth.xlsb");

    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::FormulaDepth(64))
        ),
        "Expected XlsbError::FormulaDepth"
    );
}

#[test]
fn test_xlsb_unknown_record_before_names() {
    // Test that the body of an unsupported record is skipped and not read as the
    // next record. See issue #760.
    let xlsb: Xlsb<_> = wb("unknown_record_before_names.xlsb");
    assert_eq!(xlsb.sheet_names(), vec!["Sheet1"]);
    assert!(xlsb.defined_names().is_empty());
}

#[test]
fn test_xlsb_shared_string_index_out_of_range() {
    // Test that a BrtCellIsst record whose index is past the shared strings
    // table returns an error instead of panicking. See issue #799.
    let mut xlsb: Xlsb<_> = wb("shared_string_index_out_of_range.xlsb");
    assert!(
        matches!(
            xlsb.worksheet_range("Sheet1"),
            Err(calamine::XlsbError::Unrecognized { .. })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_sheet_relationship_not_found() {
    // Test that a sheet whose relationship id is not in workbook.bin.rels
    // returns an error instead of panicking. See issue #799.
    let path = test_path("sheet_relationship_not_found.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized { .. })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_relationships_namespace_prefix() {
    // Test that the relationships in workbook.bin.rels are read when their
    // elements have a namespace prefix, as Python's ElementTree writes them.
    // See issue #862.
    let mut xlsb: Xlsb<_> = wb("relationships_namespace_prefix.xlsb");
    assert_eq!(xlsb.sheet_names(), vec!["Sheet1", "Sheet2"]);

    let range = xlsb.worksheet_range("Sheet1").unwrap();
    range_eq!(range, [[String("first".to_string())]]);

    let range = xlsb.worksheet_range("Sheet2").unwrap();
    range_eq!(range, [[String("second".to_string())]]);
}

#[test]
fn test_xlsb_short_ws_dim_record() {
    // Test that a BrtWsDim record shorter than 16 bytes returns an error
    // instead of panicking. See issue #799.
    let mut xlsb: Xlsb<_> = wb("short_ws_dim_record.xlsb");
    assert!(
        matches!(
            xlsb.worksheet_range("Sheet1"),
            Err(calamine::XlsbError::Unrecognized { .. })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_short_bundle_sh_record() {
    // Test that a BrtBundleSh record whose relationship id length is past the
    // end of the record returns an error instead of panicking. See issue #799.
    let path = test_path("short_bundle_sh_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized {
                typ: "BrtBundleSh record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_empty_wb_prop_record() {
    // Test that a BrtWbProp record with no data returns an error instead of
    // panicking. See issue #799.
    let path = test_path("empty_wb_prop_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized {
                typ: "BrtWbProp record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_empty_begin_sst_record() {
    // Test that a BrtBeginSst record with no data returns an error instead of
    // panicking. See issue #847.
    let path = test_path("empty_begin_sst_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized {
                typ: "BrtBeginSst record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_empty_begin_fmts_record() {
    // Test that a BrtBeginFmts record with no data returns an error instead of
    // panicking. See issue #847.
    let path = test_path("empty_begin_fmts_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized {
                typ: "BrtBeginFmts record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_empty_begin_cell_xfs_record() {
    // Test that a BrtBeginCellXFs record with no data returns an error instead
    // of panicking. See issue #847.
    let path = test_path("empty_begin_cell_xfs_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized {
                typ: "BrtBeginCellXFs record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_empty_extern_sheet_record() {
    // Test that a BrtExternSheet record with no data returns an error instead
    // of panicking. See issue #847.
    let path = test_path("empty_extern_sheet_record.xlsb");
    assert!(
        matches!(
            open_workbook::<Xlsb<_>, _>(path),
            Err(calamine::XlsbError::Unrecognized {
                typ: "BrtExternSheet record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_short_cell_record() {
    // Test that a BrtCellIsst record that ends before the shared string index
    // returns an error instead of reading the bytes of an earlier record. See
    // issue #799.
    let mut xlsb: Xlsb<_> = wb("short_cell_record.xlsb");
    assert!(
        matches!(
            xlsb.worksheet_range("Sheet1"),
            Err(calamine::XlsbError::Unrecognized {
                typ: "cell record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xlsb_short_formula_record() {
    // Test that a BrtFmlaNum record whose formula length is past the end of
    // the record returns an error instead of panicking. See issue #799.
    let mut xlsb: Xlsb<_> = wb("short_formula_record.xlsb");
    assert!(
        matches!(
            xlsb.worksheet_formula("Sheet1"),
            Err(calamine::XlsbError::Unrecognized {
                typ: "formula record length",
                ..
            })
        ),
        "Expected XlsbError::Unrecognized"
    );
}

#[test]
fn test_xls_cfb_short_directory_chunk_does_not_panic() {
    // Test that a compound file whose directory stream length is not a multiple
    // of 128 returns a Cfb error instead of panicking.
    let path = test_path("cfb_dir_short_chunk_panic.xls");
    assert!(
        matches!(open_workbook::<Xls<_>, _>(path), Err(XlsError::Cfb(_))),
        "Is expected to return a Cfb error"
    );
}

#[test]
fn test_xls_cfb_difat_chain_does_not_oom() {
    // Test that a compound file with a cyclic DIFAT chain is rejected without
    // unbounded allocation. See pull request #762.
    let path = test_path("cfb_difat_oom.xls");
    assert!(open_workbook::<Xls<_>, _>(path).is_err());
}

#[test]
fn test_xls_cfb_fat_filler() {
    // Test that an xls file whose unused FAT entries are filled with end of
    // chain markers instead of free sector markers, as SheetJS writes them, is
    // read the same as the original file. See issue #837.
    let mut xls: Xls<_> = wb("xls_cfb_fat_filler.xls");
    let mut original: Xls<_> = wb("date.xls");
    let range = xls.worksheet_range("Sheet1").unwrap();
    let expected = original.worksheet_range("Sheet1").unwrap();

    assert_eq!(range, expected);
}

#[test]
fn test_xls_boundsheet_offset_past_end() {
    // Test that a sheet offset past the end of the workbook stream returns an
    // error instead of panicking. See issue #818.
    let path = test_path("boundsheet_offset_past_end.xls");
    assert!(open_workbook::<Xls<_>, _>(path).is_err());
}

#[test]
fn test_xls_short_global_records() {
    // Test that zero-length global records return an error instead of
    // panicking. See issue #818.
    let cases = [
        ("short_bof.xls", "BOF"),
        ("short_codepage.xls", "CodePage"),
        ("short_externsheet.xls", "ExternSheet"),
    ];
    for (name, want) in cases {
        let path = test_path(name);
        match open_workbook::<Xls<_>, _>(path) {
            Err(XlsError::Len { typ, .. }) => assert_eq!(typ, want, "{name}"),
            Err(e) => panic!("{name}: expected a length error, got {e}"),
            Ok(_) => panic!("{name}: expected a length error"),
        }
    }
}

#[test]
fn test_xlsx_deserialize_header_not_found() {
    // Test that building a deserializer with a header that isn't in the header
    // row return an error naming that header.
    let mut excel: Xlsx<_> = wb("temperature.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    let result = calamine::RangeDeserializerBuilder::with_headers(&["temperature"])
        .from_range::<_, Vec<Data>>(&range);

    assert!(matches!(
        result,
        Err(calamine::DeError::HeaderNotFound(ref header)) if header == "temperature"
    ));
}

#[test]
fn test_xlsx_deserialize_as_f64_or_none() {
    // Test that deserialize_as_f64_or_none() returns None for a call that can't
    // be read as an f64, and that an empty cell is skipped during map
    // deserialization so that the field takes its serde default.
    #[derive(serde_derive::Deserialize)]
    struct Row {
        label: std::string::String,
        #[serde(default, deserialize_with = "calamine::deserialize_as_f64_or_none")]
        value: Option<f64>,
        #[serde(default)]
        notes: std::string::String,
    }

    let mut excel: Xlsx<_> = wb("temperature-fallible.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    let rows: Vec<Row> = calamine::RangeDeserializerBuilder::with_deserialize_headers::<Row>()
        .from_range(&range)
        .unwrap()
        .collect::<Result<_, _>>()
        .unwrap();

    assert_eq!(rows.len(), 4);

    assert_eq!(rows[0].label, "celsius");
    assert_eq!(rows[0].value, Some(22.2222));
    assert_eq!(rows[0].notes, "measured");

    assert_eq!(rows[1].label, "fahrenheit");
    assert_eq!(rows[1].value, Some(72.0));
    assert_eq!(rows[1].notes, "converted");

    assert_eq!(rows[2].label, "kelvin");
    assert_eq!(rows[2].value, None);
    assert_eq!(rows[2].notes, "");

    assert_eq!(rows[3].label, "rankine");
    assert_eq!(rows[3].value, None);
    assert_eq!(rows[3].notes, "derived");
}

#[test]
fn test_xlsx_deserialize_as_f64_or_string() {
    // Test that deserialize_as_f64_or_string() keeps the original cell value as
    // a string when it can't be read as an f64.
    fn missing_value() -> Result<f64, std::string::String> {
        Err(std::string::String::new())
    }

    #[derive(serde_derive::Deserialize)]
    struct Row {
        label: std::string::String,
        #[serde(
            default = "missing_value",
            deserialize_with = "calamine::deserialize_as_f64_or_string"
        )]
        value: Result<f64, std::string::String>,
    }

    let mut excel: Xlsx<_> = wb("temperature-fallible.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    let rows: Vec<Row> = calamine::RangeDeserializerBuilder::with_deserialize_headers::<Row>()
        .from_range(&range)
        .unwrap()
        .collect::<Result<_, _>>()
        .unwrap();

    assert_eq!(rows.len(), 4);

    assert_eq!(rows[0].label, "celsius");
    assert_eq!(rows[0].value, Ok(22.2222));

    assert_eq!(rows[1].label, "fahrenheit");
    assert_eq!(rows[1].value, Ok(72.0));

    assert_eq!(rows[2].label, "kelvin");
    assert_eq!(rows[2].value, Err(std::string::String::new()));

    assert_eq!(rows[3].label, "rankine");
    assert_eq!(rows[3].value, Err("N/A".to_string()));
}

#[test]
fn test_xlsx_deserialize_flatten() {
    // Test that columns which don't match a named struct field are captured by
    // a flattened map field.
    #[derive(serde_derive::Deserialize)]
    struct StationRow {
        #[serde(rename = "Station")]
        station: std::string::String,
        #[serde(flatten)]
        readings: std::collections::HashMap<std::string::String, f64>,
    }

    let mut excel: Xlsx<_> = wb("readings.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    let rows: Vec<StationRow> = calamine::RangeDeserializerBuilder::new()
        .from_range(&range)
        .unwrap()
        .collect::<Result<_, _>>()
        .unwrap();

    assert_eq!(rows.len(), 3);

    assert_eq!(rows[0].station, "London");
    assert_eq!(rows[1].station, "Paris");
    assert_eq!(rows[2].station, "Berlin");

    assert_eq!(rows[0].readings.len(), 3);
    assert_eq!(rows[0].readings["Celsius"], 15.0);
    assert_eq!(rows[0].readings["Humidity"], 72.0);
    assert_eq!(rows[0].readings["Pressure"], 1013.0);
}

#[test]
fn test_xlsx_oversized_sparse_range() {
    // Test that a sheet whose cells imply a range larger than MAX_CELLS returns
    // an error instead of aborting on allocation. See issue #693.
    let mut xlsx: Xlsx<_> = wb("oversized_sparse_range.xlsx");
    let name = xlsx.sheet_names()[0].clone();
    assert!(matches!(
        xlsx.worksheet_range(&name),
        Err(calamine::XlsxError::CellLimitExceeded { .. })
    ));
}

#[test]
fn test_all_from_sparse_cell_limit() {
    // Test that Range::from_sparse() returns an error for a range larger than
    // MAX_CELLS. See issue #693.
    use calamine::{Cell, CellLimitExceeded, Range, MAX_CELLS};
    let cells = vec![
        Cell::new((0, 0), 1usize),
        Cell::new((1_048_575, 16_383), 2usize),
    ];
    let err = Range::from_sparse(cells).unwrap_err();
    assert_eq!(
        err,
        CellLimitExceeded {
            requested: 17_179_869_184,
            max: MAX_CELLS
        }
    );

    // A sparse range within the limit still loads.
    let cells = vec![Cell::new((0, 0), 1usize), Cell::new((9_999, 9_999), 2usize)];
    assert_eq!(
        Range::from_sparse(cells).unwrap().get_size(),
        (10_000, 10_000)
    );
}

#[test]
fn test_xls_max_cells() {
    // Test that XlsOptions::max_cells limits the cells in the worksheet and
    // formula ranges of all the sheets, not of each sheet. See issue #816.
    use calamine::{XlsOptions, MAX_CELLS};

    assert_eq!(XlsOptions::default().max_cells, MAX_CELLS);

    // The ranges of issues.xls hold 23 cells in all, and at most 8 in one sheet.
    let file = BufReader::new(File::open(test_path("issues.xls")).unwrap());
    let mut options = XlsOptions::default();
    options.max_cells = 22;
    let result = Xls::new_with_options(file, options);

    assert!(matches!(
        result,
        Err(XlsError::CellLimitExceeded {
            requested: 23,
            max: 22
        })
    ));

    let file = BufReader::new(File::open(test_path("issues.xls")).unwrap());
    let mut options = XlsOptions::default();
    options.max_cells = 23;
    let result = Xls::new_with_options(file, options);

    assert!(result.is_ok());
}

#[test]
fn test_xlsx_newer_error_values() {
    // Test that newer Excel error values stored as cached text are read from
    // an xlsx file. See issue #754.
    let mut xlsx: Xlsx<_> = wb("new_error_values.xlsx");
    let range = xlsx.worksheet_range("Cached").unwrap();
    let errors = [
        Spill,
        Calc,
        Field,
        Blocked,
        Connect,
        Busy,
        Unknown,
        Python,
        GettingData,
    ];
    for (row, error) in errors.into_iter().enumerate() {
        assert_eq!(range.get_value((row as u32 + 1, 1)), Some(&Error(error)));
    }
}

#[test]
fn test_xlsx_unrecognized_error_value() {
    // Test that an error value that calamine doesn't recognise is returned as
    // `Other` instead of failing the whole sheet. See issue #754.
    let mut xlsx: Xlsx<_> = wb("unrecognized_error_value.xlsx");
    let range = xlsx.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [Error(Other("#FOO!".to_string()))],
            [Error(Other("#A&B!".to_string()))],
            [Error(NA)],
            [Float(1.0)],
        ]
    );
    assert_eq!(range.get_value((0, 0)).unwrap().to_string(), "#FOO!");
}

#[test]
fn test_xlsx_non_utf8_zip_entry_name() {
    // Test that a zip entry whose name isn't valid UTF-8 doesn't prevent the
    // workbook from being read. The entry names are matched as bytes and never
    // decoded, so the entry is ignored like any other unreferenced part.
    let mut excel: Xlsx<_> = wb("non_utf8_zip_entry_name.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(range.get_size(), (3, 2));
    assert_eq!(range.get_value((0, 0)), Some(&String("label".to_string())));
    assert_eq!(range.get_value((0, 1)), Some(&String("value".to_string())));
    assert_eq!(
        range.get_value((1, 0)),
        Some(&String("celsius".to_string()))
    );
    assert_eq!(range.get_value((1, 1)), Some(&Float(22.2222)));
    assert_eq!(
        range.get_value((2, 0)),
        Some(&String("fahrenheit".to_string()))
    );
    assert_eq!(range.get_value((2, 1)), Some(&Float(72.0)));
}

#[test]
fn test_xlsx_v_whitespace() {
    // Test that a shared string index or a number padded with spaces in a `<v>`
    // element is read as if it had no spaces. The file is hand-made: Excel
    // doesn't write the spaces, but it reads these cells as expected.
    let mut xlsx: Xlsx<_> = wb("xlsx_v_whitespace.xlsx");
    let range = xlsx.worksheet_range("Sheet1").unwrap();
    range_eq!(
        range,
        [
            [
                String("two".to_string()),
                String("two".to_string()),
                String("one".to_string())
            ],
            [Float(0.0003), Float(0.0003), Float(2.5)],
        ]
    );
}

#[test]
fn test_all_zip_local_header_mismatch() {
    // Test that a zip entry whose local header name doesn't match its central
    // directory name returns a zip error when it is read, either when the file
    // is opened or when the sheet is read. See issue #748.
    let path = test_path("zip_local_header_mismatch.xlsx");
    let result =
        open_workbook::<Xlsx<_>, _>(path).and_then(|mut excel| excel.worksheet_range("Sheet1"));
    assert!(matches!(result, Err(calamine::XlsxError::Zip(_))));

    let path = test_path("zip_local_header_mismatch.xlsb");
    let result =
        open_workbook::<Xlsb<_>, _>(path).and_then(|mut excel| excel.worksheet_range("Sheet1"));
    assert!(matches!(result, Err(calamine::XlsbError::Zip(_))));

    let path = test_path("zip_local_header_mismatch.ods");
    let result =
        open_workbook::<Ods<_>, _>(path).and_then(|mut excel| excel.worksheet_range("Sheet1"));
    assert!(matches!(result, Err(calamine::OdsError::Zip(_))));
}

#[test]
fn test_all_zip_local_header_mismatch_vba() {
    // Test that a VBA project whose zip local header name doesn't match its
    // central directory name returns a zip error instead of being read as a
    // missing VBA project.
    let path = test_path("zip_local_header_mismatch_vba.xlsm");
    let result = open_workbook::<Xlsx<_>, _>(path).and_then(|mut excel| excel.vba_project());
    assert!(matches!(result, Err(calamine::XlsxError::Zip(_))));

    let path = test_path("zip_local_header_mismatch_vba.xlsb");
    let result = open_workbook::<Xlsb<_>, _>(path).and_then(|mut excel| excel.vba_project());
    assert!(matches!(result, Err(calamine::XlsbError::Zip(_))));
}

#[test]
fn test_xlsx_zip_local_header_time_mismatch() {
    // Test that a file whose zip local headers have a different last modified
    // time than the central directory can be read. See issue #844.
    let mut excel: Xlsx<_> = wb("zip_time_mismatch.xlsx");
    let range = excel.worksheet_range("Sheet1").unwrap();

    assert_eq!(range.get_value((0, 0)), Some(&String("label".to_string())));
}

#[test]
#[should_panic(expected = "invalid range bounds")]
fn test_all_range_new_end_column_before_start() {
    // Test that a range whose end column is before its start column panics,
    // even though its end row is after its start row.
    let _ = Range::<Data>::new((0, 5), (3, 1));
}

#[test]
fn test_all_range_set_value_below_last_row() {
    // Test that setting a value below the last row of a range grows it by the
    // missing rows only, without adding an extra row.
    let mut range = Range::<Data>::new((0, 0), (1, 1));
    range.set_value((3, 0), Data::Int(42));

    assert_eq!(range.end(), Some((3, 1)));
    assert_eq!(range.get_size(), (4, 2));
    assert_eq!(range.rows().count(), 4);
    assert_eq!(range.cells().count(), 8);
    assert_eq!(
        range.rows().next_back(),
        Some(&[Data::Int(42), Data::Empty][..])
    );
}

#[test]
fn test_all_range_set_value_on_empty_range() {
    // Test that setting the first value of an empty range expands it to a
    // one-cell range at that position. See issue #917.
    let mut range = Range::<Data>::empty();
    range.set_value((0, 0), Data::Int(1));

    assert_eq!(range.start(), Some((0, 0)));
    assert_eq!(range.end(), Some((0, 0)));
    assert_eq!(range.get_size(), (1, 1));
    assert_eq!(range.get_value((0, 0)), Some(&Data::Int(1)));

    let mut range = Range::<Data>::empty();
    range.set_value((2, 3), Data::Int(42));

    assert_eq!(range.start(), Some((2, 3)));
    assert_eq!(range.end(), Some((2, 3)));
    assert_eq!(range.get_size(), (1, 1));
    assert_eq!(range.get_value((2, 3)), Some(&Data::Int(42)));
    assert_eq!(range.get_value((0, 0)), None);
}

#[test]
fn test_all_range_into_rows() {
    // Test that empty ranges yield no rows and offset ranges move cells
    // in row order without cloning. See issue #173.
    let mut empty = Range::<Data>::empty().into_rows();
    assert_eq!(empty.size_hint(), (0, Some(0)));
    assert_eq!(empty.next(), None);

    let label = std::string::String::from("first");
    let label_ptr = label.as_ptr();
    let mut range = Range::new((3, 4), (4, 5));
    range.set_value((3, 4), Data::String(label));
    range.set_value((4, 5), Data::Int(42));

    let mut rows = range.into_rows();
    assert_eq!(rows.len(), 2);
    assert_eq!(rows.size_hint(), (2, Some(2)));

    let cloned = rows.clone();
    assert_eq!(cloned.len(), 2);

    let first = rows.next().unwrap();
    let expected_first = vec![
        Data::String(std::string::String::from("first")),
        Data::Empty,
    ];
    assert_eq!(first, expected_first);

    let Data::String(label) = &first[0] else {
        panic!("expected a string cell");
    };
    assert_eq!(label.as_ptr(), label_ptr);
    assert_eq!(rows.size_hint(), (1, Some(1)));
    assert_eq!(rows.next(), Some(vec![Data::Empty, Data::Int(42)]));
    assert_eq!(rows.len(), 0);
    assert_eq!(rows.next(), None);

    let mut xlsx: Xlsx<_> = wb("xlsx_v_whitespace.xlsx");
    let sheet = xlsx.worksheet_range("Sheet1").unwrap();
    let expected: Vec<Vec<Data>> = sheet.rows().map(|r| r.to_vec()).collect();
    assert_eq!(sheet.into_rows().collect::<Vec<_>>(), expected);
}

// Where possible try to avoid adding tests to the end of the file since that it
// is likely to cause merge conflicts with upstream changes. If your test is
// related to a similar test above then place it near that test. If the test is
// entirely new, then it can be added at the end of the file, above this comment.
