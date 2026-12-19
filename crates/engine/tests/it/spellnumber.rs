//! Integration tests for SPELLNUMBER and the formulas.convertToWords command.

use gridcraft_core::{CellRef, Value};
use gridcraft_engine::Session;
use gridcraft_xlsx::{read_xlsx, write_xlsx};
use serde_json::json;

fn sheet_idx(s: &Session, name: &str) -> usize {
    s.doc().unwrap().wb.sheets.iter().position(|sh| sh.name == name).unwrap()
}

#[test]
fn spellnumber_cross_sheet_recalc_and_xlsx_roundtrip() {
    let mut s = Session::new();
    s.new_workbook();
    s.execute("home.insertSheet", json!({"name": "Sheet2"})).unwrap();
    let s1 = sheet_idx(&s, "Sheet1");
    let s2 = sheet_idx(&s, "Sheet2");

    s.execute("cell.set", json!({"sheet": s2, "cell": "A1", "input": "1250"})).unwrap();
    s.execute("cell.set", json!({"sheet": s1, "cell": "A1", "input": "12.5"})).unwrap();
    s.execute("cell.set", json!({"sheet": s1, "cell": "B1", "input": "=SPELLNUMBER(A1)"})).unwrap();
    s.execute("cell.set", json!({"sheet": s1, "cell": "C1", "input": "=SPELLNUMBER(Sheet2!A1)"})).unwrap();
    s.execute("cell.set", json!({"sheet": s2, "cell": "B1", "input": "=SPELLNUMBER(A1)"})).unwrap();

    let b1 = CellRef::new(0, 1);
    let c1 = CellRef::new(0, 2);
    let doc = s.doc().unwrap();
    assert_eq!(doc.wb.sheet(s1).unwrap().value(b1), Value::text("twelve and 50/100"));
    assert_eq!(doc.wb.sheet(s1).unwrap().value(c1), Value::text("one thousand two hundred fifty"));
    assert_eq!(doc.wb.sheet(s2).unwrap().value(b1), Value::text("one thousand two hundred fifty"));

    // Updating the source cell recalculates cross-sheet dependents.
    s.execute("cell.set", json!({"sheet": s2, "cell": "A1", "input": "-5"})).unwrap();
    let doc = s.doc().unwrap();
    assert_eq!(doc.wb.sheet(s1).unwrap().value(c1), Value::text("minus five"));
    assert_eq!(doc.wb.sheet(s2).unwrap().value(b1), Value::text("minus five"));

    // Save to XLSX and reopen: formula and cached text value are preserved.
    let bytes = write_xlsx(&doc.wb).unwrap();
    let (reopened, _) = read_xlsx(&bytes).unwrap();
    let sh1 = reopened.sheet(s1).unwrap();
    let b1_cell = sh1.cell(b1).unwrap();
    let c1_cell = sh1.cell(c1).unwrap();
    assert!(b1_cell.formula.is_some());
    assert!(c1_cell.formula.is_some());
    assert_eq!(b1_cell.value, Value::text("twelve and 50/100"));
    assert_eq!(c1_cell.value, Value::text("minus five"));
}

#[test]
fn convert_to_words_command_ignores_non_numbers_and_supports_undo_redo() {
    let mut s = Session::new();
    s.new_workbook();
    s.execute("home.insertSheet", json!({"name": "Sheet2"})).unwrap();
    let s2 = sheet_idx(&s, "Sheet2");

    s.execute("cell.set", json!({"sheet": s2, "cell": "A1", "input": "21"})).unwrap();
    s.execute("cell.set", json!({"sheet": s2, "cell": "A2", "input": "hello"})).unwrap();
    s.execute("cell.set", json!({"sheet": s2, "cell": "A4", "input": "12.5"})).unwrap();

    let res = s.execute("formulas.convertToWords", json!({"sheet": s2, "range": "A1:A4"})).unwrap();
    assert_eq!(res["converted"], 2);

    let a1 = CellRef::new(0, 0);
    let a2 = CellRef::new(1, 0);
    let a3 = CellRef::new(2, 0);
    let a4 = CellRef::new(3, 0);

    let sh2 = s.doc().unwrap().wb.sheet(s2).unwrap();
    assert_eq!(sh2.value(a1), Value::text("twenty-one"));
    assert!(sh2.cell(a1).unwrap().formula.is_none());
    assert_eq!(sh2.value(a2), Value::text("hello"));
    assert!(sh2.value(a3).is_empty());
    assert_eq!(sh2.value(a4), Value::text("twelve and 50/100"));

    // Undo restores the original numeric values.
    s.execute("edit.undo", json!({})).unwrap();
    let sh2 = s.doc().unwrap().wb.sheet(s2).unwrap();
    assert_eq!(sh2.value(a1), Value::Number(21.0));
    assert_eq!(sh2.value(a4), Value::Number(12.5));

    // Redo reapplies the word conversions.
    s.execute("edit.redo", json!({})).unwrap();
    let sh2 = s.doc().unwrap().wb.sheet(s2).unwrap();
    assert_eq!(sh2.value(a1), Value::text("twenty-one"));
    assert_eq!(sh2.value(a4), Value::text("twelve and 50/100"));
}
