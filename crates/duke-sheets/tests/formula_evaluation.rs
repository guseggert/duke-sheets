//! Tests for formula evaluation with cell references

use duke_sheets::prelude::*;
use duke_sheets::{evaluate, parse_formula, EvaluationContext, FormulaValue};
use duke_sheets_formula::EvalCache;
use std::path::PathBuf;

/// Test basic formula evaluation without cell references
#[test]
fn test_evaluate_simple_formulas() {
    // Arithmetic
    let ast = parse_formula("=1+2*3").unwrap();
    let ctx = EvaluationContext::simple();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(7.0));

    // String concatenation
    let ast = parse_formula("=\"Hello \"&\"World\"").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::String("Hello World".into()));

    // Comparison
    let ast = parse_formula("=5>3").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(true));
}

/// Test SUM function
#[test]
fn test_evaluate_sum() {
    let ast = parse_formula("=SUM(1,2,3,4,5)").unwrap();
    let ctx = EvaluationContext::simple();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(15.0));
}

/// Test IF function
#[test]
fn test_evaluate_if() {
    let ctx = EvaluationContext::simple();

    let ast = parse_formula("=IF(1>0,\"Yes\",\"No\")").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::String("Yes".into()));

    let ast = parse_formula("=IF(1<0,\"Yes\",\"No\")").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::String("No".into()));
}

#[test]
fn test_if_lazy_branches_in_workbook() {
    let mut wb = Workbook::new();
    let cases = [
        // The blank template row must not evaluate arithmetic on text.
        ("=IF(A1=\"\",\"\",A1*2)", CellValue::string("")),
        ("=IF(A2=\"\",\"\",A2*2)", CellValue::Number(42.0)),
        ("=IF(A3,7,8)", CellValue::Number(8.0)),
        ("=IF(A3,7)", CellValue::Boolean(false)),
        ("=NOT(A3)", CellValue::Boolean(true)),
        ("=IF(FALSE,\"invalid\"*2,7)", CellValue::Number(7.0)),
        ("=IF(TRUE,7,\"invalid\"*2)", CellValue::Number(7.0)),
        ("=IF(TRUE,1/0,7)", CellValue::Error(CellError::Div0)),
        ("=IF(FALSE,7,1/0)", CellValue::Error(CellError::Div0)),
        ("=IF(1/0,7,8)", CellValue::Error(CellError::Div0)),
        ("=IF(FALSE,\"invalid\"*2)", CellValue::Boolean(false)),
        ("=IFERROR(A1*2,0)", CellValue::Number(0.0)),
        ("=ISERROR(A1*2)", CellValue::Boolean(true)),
    ];
    {
        let sheet = wb.worksheet_mut(0).unwrap();
        // A formula returning an empty string is typical in template rows; A3 stays empty.
        sheet.set_cell_formula("A1", "=\"\"").unwrap();
        sheet.set_cell_value("A2", 21.0).unwrap();
        for (row, (formula, _)) in cases.iter().enumerate() {
            sheet
                .set_cell_formula(&format!("B{}", row + 1), formula)
                .unwrap();
        }
    }

    let stats = wb.calculate().unwrap();
    assert_eq!(stats.errors, 0);

    let sheet = wb.worksheet(0).unwrap();
    for (row, (formula, expected)) in cases.iter().enumerate() {
        assert_eq!(sheet.get_value_at(row as u32, 1), *expected, "{formula}");
    }
}

#[test]
fn test_if_preserves_validation_and_error_handling() {
    let ctx = EvaluationContext::simple();
    for formula in ["=IF(TRUE)", "=IF(TRUE,1,2,3)"] {
        let error = evaluate(&parse_formula(formula).unwrap(), &ctx).unwrap_err();
        assert!(matches!(
            error,
            duke_sheets_formula::FormulaError::ArgumentCount { .. }
        ));
    }
    for formula in [
        "=IF(TRUE,UNKNOWN_FUNC(),7)",
        "=IF(FALSE,7,UNKNOWN_FUNC())",
        "=IF(UNKNOWN_FUNC(),7,8)",
        "=AND(FALSE,UNKNOWN_FUNC())",
        "=OR(TRUE,UNKNOWN_FUNC())",
    ] {
        assert!(
            matches!(
                evaluate(&parse_formula(formula).unwrap(), &ctx),
                Err(duke_sheets_formula::FormulaError::UnknownFunction(_))
            ),
            "{formula}"
        );
    }
    for (formula, expected) in [
        ("=IF(TRUE,7,UNKNOWN_FUNC())", FormulaValue::Number(7.0)),
        ("=IF(FALSE,UNKNOWN_FUNC(),8)", FormulaValue::Number(8.0)),
        ("=IF(FALSE,UNKNOWN_FUNC())", FormulaValue::Boolean(false)),
        (
            "=IF(1/0,UNKNOWN_FUNC(),UNKNOWN_FUNC())",
            FormulaValue::Error(CellError::Div0),
        ),
        (
            "=IF(TRUE,\"invalid\"*2,7)",
            FormulaValue::Error(CellError::Value),
        ),
        (
            "=IF(FALSE,7,\"invalid\"*2)",
            FormulaValue::Error(CellError::Value),
        ),
        (
            "=IF(\"invalid\"*2,7,8)",
            FormulaValue::Error(CellError::Value),
        ),
        (
            "=AND(FALSE,\"invalid\"*2)",
            FormulaValue::Error(CellError::Value),
        ),
        (
            "=OR(TRUE,\"invalid\"*2)",
            FormulaValue::Error(CellError::Value),
        ),
        ("=IF(2,7,\"invalid\"*2)", FormulaValue::Number(7.0)),
        ("=IF(0,\"invalid\"*2,8)", FormulaValue::Number(8.0)),
        ("=IF(\"TRUE\",7,8)", FormulaValue::Error(CellError::Value)),
        ("=IF(A1,7,8)", FormulaValue::Number(8.0)),
        ("=NOT(A1)", FormulaValue::Boolean(true)),
        ("=AND(FALSE,1/0)", FormulaValue::Error(CellError::Div0)),
        ("=OR(TRUE,1/0)", FormulaValue::Error(CellError::Div0)),
    ] {
        assert_eq!(
            evaluate(&parse_formula(formula).unwrap(), &ctx).unwrap(),
            expected,
            "{formula}"
        );
    }
}

#[test]
fn test_scalar_arithmetic_returns_value_error() {
    let ctx = EvaluationContext::simple();
    for (formula, expected) in [
        ("=\"invalid\"+1", FormulaValue::Error(CellError::Value)),
        ("=1-\"invalid\"", FormulaValue::Error(CellError::Value)),
        ("=\"invalid\"*2", FormulaValue::Error(CellError::Value)),
        ("=\"invalid\"/2", FormulaValue::Error(CellError::Value)),
        ("=\"invalid\"^2", FormulaValue::Error(CellError::Value)),
        ("=-\"invalid\"", FormulaValue::Error(CellError::Value)),
        ("=\"invalid\"%", FormulaValue::Error(CellError::Value)),
        ("=IFERROR(\"invalid\"*2,99)", FormulaValue::Number(99.0)),
        ("=ISERROR(\"invalid\"*2)", FormulaValue::Boolean(true)),
        ("=ISERR(\"invalid\"*2)", FormulaValue::Boolean(true)),
        ("=ERROR.TYPE(\"invalid\"*2)", FormulaValue::Number(3.0)),
    ] {
        assert_eq!(
            evaluate(&parse_formula(formula).unwrap(), &ctx).unwrap(),
            expected,
            "{formula}"
        );
    }
}

#[test]
fn test_lazy_branch_evaluation_for_conditionals() {
    let ctx = EvaluationContext::simple();
    for (formula, expected) in [
        // IFERROR skips fallback when primary succeeds
        ("=IFERROR(42,UNKNOWN_FUNC())", FormulaValue::Number(42.0)),
        ("=IFERROR(1/0,7)", FormulaValue::Number(7.0)),
        // IFNA skips fallback unless primary is #N/A
        ("=IFNA(42,UNKNOWN_FUNC())", FormulaValue::Number(42.0)),
        (
            "=IFNA(1/0,UNKNOWN_FUNC())",
            FormulaValue::Error(CellError::Div0),
        ),
        (
            "=IFNA(\"invalid\"*2,UNKNOWN_FUNC())",
            FormulaValue::Error(CellError::Value),
        ),
        ("=IFNA(NA(),7)", FormulaValue::Number(7.0)),
        // IFS skips unmatched values and all conditions/values after the first TRUE
        (
            "=IFS(TRUE,1,UNKNOWN_FUNC(),UNKNOWN_FUNC())",
            FormulaValue::Number(1.0),
        ),
        (
            "=IFS(FALSE,UNKNOWN_FUNC(),TRUE,2,TRUE,UNKNOWN_FUNC())",
            FormulaValue::Number(2.0),
        ),
        ("=IFS(A1,UNKNOWN_FUNC(),TRUE,3)", FormulaValue::Number(3.0)),
        (
            "=IFS(UNKNOWN_FUNC(),1,FALSE)",
            FormulaValue::Error(CellError::Value),
        ),
        // SWITCH skips non-matching results, later cases, and unused default
        (
            "=SWITCH(1,1,\"one\",UNKNOWN_FUNC(),UNKNOWN_FUNC(),UNKNOWN_FUNC())",
            FormulaValue::String("one".into()),
        ),
        (
            "=SWITCH(2,1,UNKNOWN_FUNC(),2,\"two\",UNKNOWN_FUNC())",
            FormulaValue::String("two".into()),
        ),
        (
            "=SWITCH(99,1,UNKNOWN_FUNC(),\"default\")",
            FormulaValue::String("default".into()),
        ),
        (
            "=SWITCH(1/0,UNKNOWN_FUNC(),UNKNOWN_FUNC())",
            FormulaValue::Error(CellError::Div0),
        ),
        // CHOOSE evaluates only the selected choice
        (
            "=CHOOSE(1,\"a\",UNKNOWN_FUNC())",
            FormulaValue::String("a".into()),
        ),
        (
            "=CHOOSE(2,UNKNOWN_FUNC(),\"b\",UNKNOWN_FUNC())",
            FormulaValue::String("b".into()),
        ),
        (
            "=CHOOSE(0,UNKNOWN_FUNC(),UNKNOWN_FUNC())",
            FormulaValue::Error(CellError::Value),
        ),
        (
            "=CHOOSE(1/0,UNKNOWN_FUNC())",
            FormulaValue::Error(CellError::Div0),
        ),
    ] {
        assert_eq!(
            evaluate(&parse_formula(formula).unwrap(), &ctx).unwrap(),
            expected,
            "{formula}"
        );
    }

    for formula in [
        "=IFERROR(1/0,UNKNOWN_FUNC())",
        "=IFNA(NA(),UNKNOWN_FUNC())",
        "=IFS(TRUE,UNKNOWN_FUNC())",
        "=SWITCH(1,1,UNKNOWN_FUNC())",
        "=SWITCH(99,1,\"one\",UNKNOWN_FUNC())",
        "=CHOOSE(2,\"a\",UNKNOWN_FUNC())",
    ] {
        assert!(
            matches!(
                evaluate(&parse_formula(formula).unwrap(), &ctx),
                Err(duke_sheets_formula::FormulaError::UnknownFunction(_))
            ),
            "{formula}"
        );
    }
}

/// Test formula evaluation with cell references
#[test]
fn test_evaluate_with_cell_references() {
    // Create a workbook with some data
    let mut wb = Workbook::new();
    let sheet = wb.worksheet_mut(0).unwrap();

    sheet.set_cell_value("A1", 10.0).unwrap();
    sheet.set_cell_value("A2", 20.0).unwrap();
    sheet.set_cell_value("A3", 30.0).unwrap();
    sheet.set_cell_value("B1", 5.0).unwrap();

    // Create evaluation context with workbook reference
    let ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);

    // Test simple cell reference
    let ast = parse_formula("=A1").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(10.0));

    // Test cell reference in arithmetic
    let ast = parse_formula("=A1+B1").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(15.0));

    // Test cell reference in comparison
    let ast = parse_formula("=A1>B1").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(true));
}

/// Test formula evaluation with range references
#[test]
fn test_evaluate_with_range_references() {
    let mut wb = Workbook::new();
    let sheet = wb.worksheet_mut(0).unwrap();

    sheet.set_cell_value("A1", 10.0).unwrap();
    sheet.set_cell_value("A2", 20.0).unwrap();
    sheet.set_cell_value("A3", 30.0).unwrap();

    let ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);

    // Test SUM with range
    let ast = parse_formula("=SUM(A1:A3)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(60.0));

    // Test AVERAGE with range
    let ast = parse_formula("=AVERAGE(A1:A3)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(20.0));

    // Test MIN/MAX with range
    let ast = parse_formula("=MIN(A1:A3)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(10.0));

    let ast = parse_formula("=MAX(A1:A3)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(30.0));
}

/// Test complex nested formulas
#[test]
fn test_evaluate_complex_formulas() {
    let mut wb = Workbook::new();
    let sheet = wb.worksheet_mut(0).unwrap();

    sheet.set_cell_value("A1", 100.0).unwrap();
    sheet.set_cell_value("A2", 50.0).unwrap();
    sheet.set_cell_value("B1", 0.1).unwrap(); // 10%

    let ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);

    // Calculate: IF A1 > A2, calculate 10% of A1, else calculate 10% of A2
    let ast = parse_formula("=IF(A1>A2,A1*B1,A2*B1)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(10.0));

    // Nested SUM and multiplication
    let ast = parse_formula("=SUM(A1,A2)*B1").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(15.0));
}

/// Test error propagation in formulas
#[test]
fn test_error_propagation() {
    let ctx = EvaluationContext::simple();

    // Division by zero
    let ast = parse_formula("=1/0").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert!(matches!(result, FormulaValue::Error(_)));

    // Error in arithmetic propagates
    let ast = parse_formula("=1/0+5").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert!(matches!(result, FormulaValue::Error(_)));
}

/// Test empty cell handling
#[test]
fn test_empty_cell_handling() {
    let mut wb = Workbook::new();
    let sheet = wb.worksheet_mut(0).unwrap();

    sheet.set_cell_value("A1", 10.0).unwrap();
    // A2 is empty
    sheet.set_cell_value("A3", 30.0).unwrap();

    let ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);

    // Empty cells are treated as 0 in arithmetic
    let ast = parse_formula("=A1+A2").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(10.0)); // 10 + 0

    // SUM ignores empty cells
    let ast = parse_formula("=SUM(A1:A3)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Number(40.0)); // 10 + 0 + 30
}

/// Test string operations
#[test]
fn test_string_operations() {
    let mut wb = Workbook::new();
    let sheet = wb.worksheet_mut(0).unwrap();

    sheet.set_cell_value("A1", "Hello").unwrap();
    sheet.set_cell_value("B1", "World").unwrap();

    let ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);

    // String concatenation with cell references
    let ast = parse_formula("=A1&\" \"&B1").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::String("Hello World".into()));
}

/// Test boolean functions
#[test]
fn test_boolean_functions() {
    let ctx = EvaluationContext::simple();

    // AND function
    let ast = parse_formula("=AND(TRUE,TRUE,TRUE)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(true));

    let ast = parse_formula("=AND(TRUE,FALSE,TRUE)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(false));

    // OR function
    let ast = parse_formula("=OR(FALSE,FALSE,TRUE)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(true));

    // NOT function
    let ast = parse_formula("=NOT(FALSE)").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(true));

    // Combined
    let ast = parse_formula("=AND(NOT(FALSE),OR(TRUE,FALSE))").unwrap();
    let result = evaluate(&ast, &ctx).unwrap();
    assert_eq!(result, FormulaValue::Boolean(true));
}

#[test]
fn test_workbook_calculate_power_zero_zero() {
    let mut wb = Workbook::new();
    {
        let sheet = wb.worksheet_mut(0).unwrap();
        sheet.set_cell_formula("A1", "=POWER(0,0)").unwrap();
    }

    let cache = EvalCache::new([(String::from("Sheet1"), 0usize)].into_iter().collect());
    let mut ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);
    ctx.eval_cache = Some(&cache);
    let ast = parse_formula(wb.worksheet(0).unwrap().get_formula_at(0, 0).unwrap()).unwrap();
    // Excel returns #NUM! for POWER(0,0)
    assert_eq!(evaluate(&ast, &ctx).unwrap(), FormulaValue::Error(CellError::Num));

    wb.calculate().unwrap();

    let sheet = wb.worksheet(0).unwrap();
    assert_eq!(sheet.get_value_at(0, 0), CellValue::Error(CellError::Num));
}

#[test]
fn test_workbook_calculate_index_zero_zero() {
    let mut wb = Workbook::new();
    {
        let sheet = wb.worksheet_mut(0).unwrap();
        sheet
            .set_cell_formula("A1", "=INDEX({1,2,3;4,5,6},0,0)")
            .unwrap();
    }

    let cache = EvalCache::new([(String::from("Sheet1"), 0usize)].into_iter().collect());
    let mut ctx = EvaluationContext::new(Some(&wb), 0, 0, 0);
    ctx.eval_cache = Some(&cache);
    let ast = parse_formula(wb.worksheet(0).unwrap().get_formula_at(0, 0).unwrap()).unwrap();
    // Excel returns first element for INDEX(2D, 0, 0)
    assert_eq!(evaluate(&ast, &ctx).unwrap(), FormulaValue::Number(1.0));

    wb.calculate().unwrap();

    let sheet = wb.worksheet(0).unwrap();
    assert_eq!(sheet.get_value_at(0, 0), CellValue::Number(1.0));
}

#[test]
fn test_loaded_parity_cells_recalculate() {
    let fixture_path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .join("data/formula-parity.xlsx");
    if !fixture_path.exists() {
        return;
    }

    let mut wb = XlsxReader::read_file(&fixture_path).unwrap();
    let tests_sheet_idx = wb.sheet_index("Tests").unwrap();
    let tests_sheet = wb.worksheet(tests_sheet_idx).unwrap();

    assert_eq!(
        tests_sheet.get_formula_at(441, 2),
        Some("=INDEX({1,2,3;4,5,6},0,0)")
    );
    assert_eq!(tests_sheet.get_formula_at(456, 2), Some("=POWER(0,0)"));

    let index_ast = parse_formula(tests_sheet.get_formula_at(441, 2).unwrap()).unwrap();
    let power_ast = parse_formula(tests_sheet.get_formula_at(456, 2).unwrap()).unwrap();

    let cache = EvalCache::new(
        [(String::from("Tests"), tests_sheet_idx)]
            .into_iter()
            .collect(),
    );
    let mut index_ctx = EvaluationContext::new(Some(&wb), tests_sheet_idx, 441, 2);
    let mut power_ctx = EvaluationContext::new(Some(&wb), tests_sheet_idx, 456, 2);
    index_ctx.eval_cache = Some(&cache);
    power_ctx.eval_cache = Some(&cache);

    assert_eq!(
        evaluate(&index_ast, &index_ctx).unwrap(),
        FormulaValue::Number(1.0) // Excel returns first element for INDEX(2D,0,0)
    );
    assert_eq!(
        evaluate(&power_ast, &power_ctx).unwrap(),
        FormulaValue::Error(CellError::Num) // Excel returns #NUM! for POWER(0,0)
    );

    wb.calculate().unwrap();

    let tests_sheet = wb.worksheet(tests_sheet_idx).unwrap();
    assert_eq!(
        tests_sheet.get_value_at(441, 2),
        CellValue::Number(1.0)
    );
    assert_eq!(tests_sheet.get_value_at(456, 2), CellValue::Error(CellError::Num));
}

/// Sheet1 has 1..5 in A1:A5 and 10..50 in B1:B5; Rates has 1..50 in A1:A50.
fn whole_range_workbook() -> Workbook {
    let mut wb = Workbook::new();
    wb.add_worksheet_with_name("Rates").unwrap();
    for (sheet, rows) in [(0, 5u32), (1, 50)] {
        let ws = wb.worksheet_mut(sheet).unwrap();
        for row in 0..rows {
            let n = f64::from(row + 1);
            ws.set_cell_value_at(row, 0, n).unwrap();
            if sheet == 0 {
                ws.set_cell_value_at(row, 1, n * 10.0).unwrap();
            }
        }
    }
    wb
}

#[test]
fn test_whole_columns_and_rows() {
    let cases = [
        ("=SUM(A:A)", 15.0),
        ("=SUM($A:B)", 165.0),
        ("=SUM(1:1)", 11.0),
        ("=SUM($2:3)", 55.0),
        ("=SUM(Rates!A:A)", 1275.0),
        ("=SUMIF(A:A,\">2\",B:B)", 120.0),
        ("=SUMIF(Rates!A:A,3,B:B)", 30.0),
        ("=SUMIFS(B:B,A:A,\">2\",A:A,\"<5\")", 70.0),
        ("=AVERAGE(B:B)", 30.0),
        ("=COUNTA(A:A)", 5.0),
        ("=SUMPRODUCT(A:A,B:B)", 550.0),
        ("=SUMPRODUCT(A:A,(B:B>20)*1)", 12.0),
        ("=SUMIF(A:A,\">2\",OFFSET(A:A,0,1))", 120.0),
        ("=VLOOKUP(3,A:B,2,FALSE)", 30.0),
        ("=INDEX(B:B,MATCH(4,A:A,0))", 40.0),
        // Blank cells below the data count here
        ("=ROWS(A:A)", 1_048_576.0),
        ("=COUNTBLANK(A:A)", 1_048_571.0),
        ("=COUNTIF(A:A,3)", 1.0),
        ("=COUNTIF(A:A,\"<>x\")", 1_048_576.0),
        ("=COUNTIFS(A:A,\"<>x\",B:B,\">20\")", 3.0),
    ];
    let mut wb = whole_range_workbook();
    let ws = wb.worksheet_mut(0).unwrap();
    for (row, (formula, _)) in (20..).zip(&cases) {
        ws.set_cell_formula_at(row, 5, formula).unwrap();
    }
    wb.calculate().unwrap();
    let ws = wb.worksheet(0).unwrap();
    for (row, (formula, expected)) in (20..).zip(&cases) {
        assert_eq!(
            ws.get_calculated_value_at(row, 5),
            Some(&CellValue::Number(*expected)),
            "{formula}"
        );
    }
}

#[test]
fn test_whole_ranges_follow_formula_cells_and_edits() {
    let mut wb = whole_range_workbook();
    let ws = wb.worksheet_mut(0).unwrap();
    // The totals come before the formula they depend on, past the data's end.
    ws.set_cell_formula("F1", "=SUM(A:A)").unwrap();
    ws.set_cell_formula("G1", "=SUM(100:100)").unwrap();
    ws.set_cell_formula("A100", "=B1*2").unwrap();
    wb.calculate().unwrap();
    let value = |wb: &Workbook, col| {
        let ws = wb.worksheet(0).unwrap();
        ws.get_calculated_value_at(0, col).cloned()
    };
    assert_eq!(value(&wb, 5), Some(CellValue::Number(35.0)));
    assert_eq!(value(&wb, 6), Some(CellValue::Number(20.0)));

    let ws = wb.worksheet_mut(0).unwrap();
    ws.set_cell_value("B1", 50.0).unwrap();
    wb.calculate().unwrap();
    assert_eq!(value(&wb, 5), Some(CellValue::Number(115.0)));
    assert_eq!(value(&wb, 6), Some(CellValue::Number(100.0)));
}

/// Formulas that differ only in their row share a parsed template; a whole row
/// is the same row from each of them.
#[test]
fn test_whole_row_is_the_same_from_every_row() {
    let mut wb = whole_range_workbook();
    let ws = wb.worksheet_mut(0).unwrap();
    for row in 20..23 {
        ws.set_cell_formula_at(row, 5, "=SUM(2:2)").unwrap();
        ws.set_cell_formula_at(row, 6, "=SUM(A:A)").unwrap();
    }
    wb.calculate().unwrap();
    let ws = wb.worksheet(0).unwrap();
    for row in 20..23 {
        assert_eq!(
            ws.get_calculated_value_at(row, 5),
            Some(&CellValue::Number(22.0))
        );
        assert_eq!(
            ws.get_calculated_value_at(row, 6),
            Some(&CellValue::Number(15.0))
        );
    }
}

/// Read as values, these would build every cell of the sheet.
#[test]
fn test_column_and_row_together_do_not_build_the_sheet() {
    let mut wb = whole_range_workbook();
    let ws = wb.worksheet_mut(0).unwrap();
    ws.set_cell_formula("F21", "=SUM(A:A 2:2)").unwrap();
    ws.set_cell_formula("F22", "=SUM(A:A*1:1)").unwrap();
    wb.calculate().unwrap();
    let ws = wb.worksheet(0).unwrap();
    for row in [20, 21] {
        assert_eq!(
            ws.get_calculated_value_at(row, 5),
            Some(&CellValue::Error(CellError::Value))
        );
    }
}
