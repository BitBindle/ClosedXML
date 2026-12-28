using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The recorded results of Excel for the sheets in the repository DnaCalc/DnaCalc. A test with a different source has a comment.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class RecordedSheetTests
{
    [TestCase("VLOOKUP(2,A1:C3,{1,2})", 2d, 20d)]
    [TestCase("VLOOKUP(2,A1:C3,{1,\"2\"})", 2d, 20d)]
    [TestCase("VLOOKUP(2,A1:C3,{1.9,2.5})", 2d, 20d)]
    // The sheet has the next two formulas with other arrays: {1;99} is a column, and {1,2,3} has three items.
    [TestCase("VLOOKUP({1,99},A1:C3,{1,2},FALSE)", 1d, XLError.NoValueAvailable)]
    [TestCase("VLOOKUP({1,3},A1:C3,{1,2})", 1d, 3d)]
    [TestCase("VLOOKUP(2,A1:C3,{1,#NUM!})", XLError.CellReference, XLError.CellReference)]
    [TestCase("VLOOKUP(2,A1:C3,{\"abc\",1})", XLError.CellReference, XLError.CellReference)]
    [TestCase("VLOOKUP(2,A1:C3,{1,FALSE})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [TestCase("VLOOKUP(2,A1:C3,{4,0})", XLError.CellReference, XLError.CellReference)]
    [TestCase("VLOOKUP(2,A1:C3,{0,4})", XLError.IncompatibleValue, XLError.IncompatibleValue)]
    [TestCase("VLOOKUP(99,A1:C3,{\"abc\",#NUM!},FALSE)", XLError.NoValueAvailable, XLError.NoValueAvailable)]
    [TestCase("HLOOKUP(2,F1:H3,{1,2})", 2d, 20d)]
    [TestCase("HLOOKUP(2,F1:H3,{#NUM!,1})", XLError.CellReference, XLError.CellReference)]
    [TestCase("HLOOKUP(2,F1:H3,{1,-3000000000})", XLError.CellReference, XLError.CellReference)]
    [TestCase("HLOOKUP(99,F1:H3,{1,\"abc\"},FALSE)", XLError.NoValueAvailable, XLError.NoValueAvailable)]
    [Issue("339")]
    public void Lookup_in_table_reads_all_numbers_of_the_result(string formula, object first, object second)
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Range("K10:L10").FormulaArrayA1 = formula;
        Assert.AreEqual(XLCellValue.FromObject(first), ws.Cell("K10").Value);
        Assert.AreEqual(XLCellValue.FromObject(second), ws.Cell("L10").Value);
    }

    [Test]
    [Issue("339")]
    public void Checked_array_has_the_shape_and_the_items_of_its_original()
    {
        var original = new ConstArray(new ScalarValue[,] { { 1, 2 }, { 3, 4 }, { 5, 6 } });
        var array = new CheckedArray(original);
        Assert.AreEqual(2, array.Width);
        Assert.AreEqual(3, array.Height);
        Assert.AreEqual(original.ViewDepth, array.ViewDepth);
        CollectionAssert.AreEqual(original, array);
    }

    [Test]
    [Issue("339")]
    public void Lookup_in_table_reads_numbers_from_cells()
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Range("K10:K11").FormulaArrayA1 = "VLOOKUP(2,A1:C3,E1:E2)";
        Assert.AreEqual(2, ws.Cell("K10").Value);
        Assert.AreEqual(20, ws.Cell("K11").Value);
        Assert.AreEqual(20, ws.Evaluate("VLOOKUP(2,A1:C3,E2)"));

        // No result is recorded for a normal formula. A normal formula uses the number in its row.
        ws.Cell("K2").FormulaA1 = "VLOOKUP(2,A1:C3,E1:E2)";
        Assert.AreEqual(20, ws.Cell("K2").Value);

        // The first number that is not valid gives the error. The array formula does not need memory for all cells of the sheet.
        ws.Range("K4:K4").FormulaArrayA1 = "VLOOKUP(2,A1:C3,Large!1:1048576)";
        wb.AddWorksheet("Large").Cell("A1").Value = 4;
        ws.RecalculateAllFormulas();
        Assert.AreEqual(XLError.CellReference, ws.Cell("K4").Value);

        // Excel for Windows has the result of an array of constants in a normal formula, but with different cells.
        ws.Cell("K3").FormulaA1 = "VLOOKUP(2,A1:C3,{2,1})";
        Assert.AreEqual(20, ws.Cell("K3").Value);

        // Excel for Windows has these results for a cell with a text.
        Assert.AreEqual(XLError.CellReference, ws.Evaluate("VLOOKUP(2,A1:C3,C1)"));
        Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("VLOOKUP(99,A1:C3,C1,FALSE)"));
    }

    // The two functions have the same rule. The result of QUARTILE.EXC is not recorded.
    [TestCase("PERCENTILE.EXC({1,#N/A,3},0)")]
    [TestCase("QUARTILE.EXC({1,#N/A,3},0)")]
    [Issue("339")]
    public void Error_in_the_numbers_comes_before_the_error_of_the_position(string formula)
    {
        Assert.AreEqual(XLError.NoValueAvailable, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    [Issue("339")]
    public void Lookup_of_many_values_checks_the_numbers_one_time()
    {
        // An array of all numbers for each item does not fit into the memory.
        using var wb = CreateLookupWorkbook(new LoadOptions { MaxCalculationMemoryBytes = 32 * 1024 * 1024 });
        var ws = wb.Worksheet(1);
        const int count = 5000;
        ws.Range(1, 12, count, 12).Value = 2;
        ws.Range(1, 13, count, 13).Value = 3;

        ws.Range(1, 14, count, 14).FormulaArrayA1 = $"VLOOKUP(L1:L{count},A1:C3,M1:M{count},FALSE)";
        Assert.AreEqual(ws.Evaluate("VLOOKUP(2,A1:C3,3,FALSE)"), ws.Cell(count, 14).Value);

        ws.Cell(count, 13).Value = 4;
        Assert.AreEqual(XLError.CellReference, ws.Cell(1, 14).Value);
    }

    // The recorded formulas are in a row without a cell of the range.
    [TestCase("FVSCHEDULE(1,A1:A3*1)")]
    [TestCase("PERCENTILE.EXC(A1:A3*1,1)")]
    [TestCase("TEXTAFTER(1,A1:A3*1)")]
    [TestCase("TEXTBEFORE(1,A1:A3*1)")]
    [TestCase("TEXTSPLIT(1,A1:A3*1)")]
    [TestCase("TEXTSPLIT(1,1,A1:A3*1)")]
    [TestCase("Z.TEST(A1:A3*1,1)")]
    [TestCase("ZTEST(A1:A3*1,1)")]
    [Issue("339")]
    public void Operator_in_normal_formula_uses_the_cell_in_the_row_of_the_formula(string formula)
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("K36").FormulaA1 = formula;
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("K36").Value);

        ws.Range("K37:K37").FormulaArrayA1 = formula;
        Assert.AreNotEqual((XLCellValue)XLError.IncompatibleValue, ws.Cell("K37").Value);
    }

    [TestCase("TRANSPOSE(A1:A3)")]
    [TestCase("TRANSPOSE(A1:A3*1)")]
    [TestCase("ROWS(TRANSPOSE(A1:A3))")]
    [TestCase("SUMPRODUCT(TRANSPOSE(A1:A3*1))")]
    [Issue("339")]
    public void Transpose_in_normal_formula_uses_the_cell_in_the_row_of_the_formula(string formula)
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("K36").FormulaA1 = formula;
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("K36").Value);

        // These results are not recorded. The row 2 has the cell A2 of the range.
        ws.Cell("K2").FormulaA1 = "SUM(TRANSPOSE(A1:A3))";
        Assert.AreEqual(2, ws.Cell("K2").Value);
        ws.Cell("L2").FormulaA1 = "SUM(FVSCHEDULE(1,A1:A3*1))";
        Assert.AreEqual(3, ws.Cell("L2").Value);

        // An array formula and an array of constants do not have implicit intersection.
        ws.Range("K37:K37").FormulaArrayA1 = formula;
        Assert.IsTrue(ws.Cell("K37").Value.IsNumber);
        ws.Cell("K38").FormulaA1 = "SUM(TRANSPOSE({1,2,3}))";
        Assert.AreEqual(6, ws.Cell("K38").Value);
        ws.Cell("K39").FormulaA1 = "ROWS(TRANSPOSE({1,2,3}*1))";
        Assert.AreEqual(3, ws.Cell("K39").Value);
    }

    // Excel for Windows has the results of the normal formulas and of the dynamic array formulas.
    [TestCase("SUM(MAP({1;2},LAMBDA(x,SUM(TRANSPOSE(A1:A3)))))", "2*SUM(A1:A3)")]
    [TestCase("SUM(BYROW(A1:B3,LAMBDA(r,SUM(TRANSPOSE(r)))))", "SUM(A1:B3)")]
    [Issue("339")]
    [Issue("483")]
    public void Transpose_in_a_lambda_intersects_the_range_in_a_normal_formula(string formula, string sum)
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("K36").FormulaA1 = formula;
        ws.Cell("K37").SetDynamicFormulaA1(formula);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("K36").Value);
        Assert.AreEqual(ws.Evaluate(sum), ws.Cell("K37").Value);
        Assert.AreEqual(ws.Evaluate(sum), ws.Evaluate(formula));
    }

    [Test]
    [Issue("339")]
    public void Transpose_as_a_value_of_a_name_uses_the_complete_range()
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("K36").FormulaA1 = "LET(f,TRANSPOSE,SUM(f(A1:A3)))";
        ws.Cell("K37").SetDynamicFormulaA1("LET(f,TRANSPOSE,SUM(f(A1:A3)))");
        Assert.AreEqual(ws.Evaluate("SUM(A1:A3)"), ws.Cell("K36").Value);
        Assert.AreEqual(ws.Evaluate("SUM(A1:A3)"), ws.Cell("K37").Value);
    }

    // Excel for Windows has the results of VLOOKUP. The results of HLOOKUP are not recorded.
    [TestCase("VLOOKUP(2,{1,2;2,5},{\"x\"})", XLError.IncompatibleValue, XLError.CellReference)]
    [TestCase("HLOOKUP(2,{1,2;2,5},{\"x\"})", XLError.IncompatibleValue, XLError.CellReference)]
    [TestCase("VLOOKUP(2,{1,2;2,5},{#N/A,1})", XLError.CellReference, XLError.CellReference)] // Not recorded
    [Issue("339")]
    public void Array_with_a_text_as_column_number_has_a_different_error_in_a_normal_formula(string formula, XLError normal, XLError dynamic)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula;
        ws.Cell("A3").SetDynamicFormulaA1(formula);
        Assert.AreEqual(normal, ws.Cell("A1").Value);
        Assert.AreEqual(dynamic, ws.Cell("A3").Value);
    }

    [Test]
    [Issue("339")]
    public void Match_type_uses_the_cell_in_the_row_of_the_formula()
    {
        using var wb = CreateLookupWorkbook();
        var ws = wb.Worksheet(1);
        ws.Range("K36:K36").FormulaArrayA1 = "MATCH(2,A1:A3,E1:E2)";
        Assert.AreEqual(XLError.CellReference, ws.Cell("K36").Value);

        // No result is recorded for these formulas. They use the documented implicit intersection.
        ws.Range("K2:K2").FormulaArrayA1 = "MATCH(2.5,A1:A3,E1:E2)";
        Assert.AreEqual(2, ws.Cell("K2").Value);
        ws.Cell("K37").FormulaA1 = "MATCH(2,A1:A3,E1:E2)";
        Assert.AreEqual(XLError.CellReference, ws.Cell("K37").Value);
        Assert.AreEqual(2, ws.Evaluate("MATCH(2.5,A1:A3,E1)"));

        // The engine of DnaCalc has this rule for a cell with a text or an error. A text in the formula has another error.
        foreach (var value in new XLCellValue[] { "abc", XLError.NoValueAvailable })
        {
            ws.Cell("Q1").Value = value;
            Assert.AreEqual(XLError.CellReference, ws.Evaluate("MATCH(2,A1:A3,Q1)"));
            ws.Range("R1:S1").FormulaArrayA1 = "MATCH({1,2},A1:A3,Q1)";
            Assert.AreEqual(XLError.CellReference, ws.Cell("S1").Value);
        }

        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("MATCH(2,A1:A3,\"abc\")"));
        ws.Cell("Q1").Value = "1";
        Assert.AreEqual(2, ws.Evaluate("MATCH(2.5,A1:A3,Q1)"));
    }

    [TestCase("MODE(A1:A5,E1)")]
    [TestCase("MODE(A1:A5,F1)")]
    [TestCase("MODE.SNGL(A1:A5,M1)")]
    [TestCase("MODE.MULT(A1:A5,N1)")]
    [Issue("339")]
    public void Mode_ignores_a_cell_with_a_text_or_a_logical_value(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 1, 2, 2, 3, 5 });
        ws.Cell("E1").Value = true;
        ws.Cell("F1").Value = "1";
        ws.Cell("M1").Value = string.Empty;
        ws.Cell("N1").Value = "x";
        Assert.AreEqual(2, ws.Evaluate(formula));
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("MODE(A1:A5,B1)"));
    }

    [TestCase("DVAR")]
    [TestCase("DSTDEV")]
    [Issue("339")]
    public void Sample_function_of_database_needs_two_numbers(string function)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "v";
        ws.Cell("A2").Value = 1E200;
        ws.Cell("B1").Value = "v";
        ws.Cell("B2").Value = "<>x";
        Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate($"{function}(A1:A2,\"v\",B1:B2)"));
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate($"{function}P(A1:A2,\"v\",B1:B2)"));
        ws.Cell("A3").Value = 1;
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate($"{function}(A1:A3,\"v\",B1:B2)"));

        // The error of a record is the result, also if there is only one number.
        ws.Cell("A3").Value = XLError.NumberInvalid;
        Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate($"{function}(A1:A3,\"v\",B1:B2)"));
    }

    [TestCase("CEILING.MATH(1.5,A1)", XLError.DivisionByZero)]
    [TestCase("CEILING.MATH(-8.1,-A1,1)", XLError.DivisionByZero)]
    [TestCase("CEILING.PRECISE(1E-300,A1)", XLError.DivisionByZero)]
    [TestCase("ISO.CEILING(1.5,A1)", XLError.DivisionByZero)]
    [TestCase("CEILING.MATH(0,A1)", 0d)]
    [TestCase("FLOOR.MATH(1.5,A1)", XLError.DivisionByZero)]
    [TestCase("FLOOR.MATH(0,A1)", XLError.DivisionByZero)]
    [TestCase("FLOOR.PRECISE(-8.1,A1)", XLError.DivisionByZero)]
    [TestCase("POWER(A1,0)", XLError.NumberInvalid)]
    [TestCase("A1^0", XLError.NumberInvalid)] // Not recorded
    [TestCase("SERIESSUM(A1,0,1,{1,2})", 1d)]
    [Issue("339")]
    public void Function_uses_zero_for_a_number_with_less_than_53_bits(string formula, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = double.Epsilon;
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula));
    }

    [TestCase(" ", " ", ".", 0d)]
    [TestCase("12 34", " ", ",", 1234d)]
    [TestCase("1 000,5", " ", ",", 10005d)]
    [TestCase("5%%", "%", ",", XLError.IncompatibleValue)]
    [TestCase("", " x", " ", XLError.IncompatibleValue)]
    [TestCase("12\u00A034", ".", ",", XLError.IncompatibleValue)]
    [TestCase("12\u200B34", ".", ",", XLError.IncompatibleValue)]
    [TestCase("12\u000B34", ".", ",", XLError.IncompatibleValue)]
    [TestCase("12\u00A034", "\u00A0", ",", 12.34)]
    [Issue("339")]
    public void Number_value_ignores_spaces_before_it_reads_the_separators(string text, string decimalSeparator, string groupSeparator, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = text;
        ws.Cell("B1").Value = decimalSeparator;
        ws.Cell("C1").Value = groupSeparator;
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate("NUMBERVALUE(A1,B1,C1)"));
    }

    [TestCase("538.9231957760", 538.9231957760001)]
    [TestCase("5.389231957760E+2", 538.9231957760001)]
    [TestCase("546645.571423980", 546645.5714239799)]
    [TestCase("3.02387185975020E-246", 3.0238718597502003E-246)]
    [TestCase("538.923195776", 538.923195776)] // Not recorded
    [Issue("339")]
    public void Text_to_number_uses_the_zeros_at_the_end(string text, double expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr($"VALUE(\"{text}\")").GetNumber());
    }

    // The sheet has a header, 11 and 12 in B2:B3, and 21 and 22 in C2:C3.
    [TestCase("INDEX(A1:C3,2)", XLError.CellReference)]
    [TestCase("SUM(INDEX(A1:C3,2))", XLError.CellReference)]
    [TestCase("SUM(INDEX(B1:C3,2,0))", 32)]
    // Not recorded
    [TestCase("INDEX(A1:C3,0)", XLError.CellReference)]
    [TestCase("SUM(INDEX((A1:A3,B1:C3),2,,2))", 32)]
    [TestCase("INDEX(A1:C3,-1)", XLError.IncompatibleValue)]
    [Issue("339")]
    public void One_index_is_not_sufficient_for_a_range_with_rows_and_columns(string formula, object expected)
    {
        using var wb = CreateNumberWorkbook();
        Assert.AreEqual(XLCellValue.FromObject(expected), wb.Worksheet(1).Evaluate(formula));
    }

    [TestCase("SUMPRODUCT({1,2},{1,2,3},{1,#N/A})", XLError.NoValueAvailable)]
    [TestCase("SUMPRODUCT(B2:B9,#REF!)", XLError.CellReference)]
    [TestCase("SUMPRODUCT({1,2},{3,4,5})", XLError.IncompatibleValue)]
    [TestCase("SUMPRODUCT({1,2},{1;2})", XLError.IncompatibleValue)]
    [TestCase("SUMPRODUCT({1,#REF!},{#N/A})", XLError.CellReference)]
    [TestCase("SUMPRODUCT({1,#REF!},#N/A)", XLError.NoValueAvailable)]
    [TestCase("SUMPRODUCT({1,#N/A},{#REF!,1})", XLError.NoValueAvailable)]
    [TestCase("SUMPRODUCT({1,#N/A},#REF!)", XLError.CellReference)]
    [TestCase("SUMPRODUCT({1,#N/A},Z9)", XLError.IncompatibleValue)]
    [Issue("339")]
    public void Error_of_an_argument_of_sumproduct_has_priority_over_the_sizes(string formula, XLError expected)
    {
        using var wb = CreateNumberWorkbook();
        Assert.AreEqual(expected, wb.Worksheet(1).Evaluate(formula));
    }

    [Test]
    [CancelAfter(20_000)]
    [Issue("339")]
    public void Error_of_an_argument_of_sumproduct_does_not_need_the_blank_cells()
    {
        using var wb = CreateNumberWorkbook();
        var ws = wb.Worksheet(1);
        Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("SUMPRODUCT(1:1048576,B1:B2)"));
        ws.Cell("C3").Value = XLError.NoValueAvailable;
        Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("SUMPRODUCT(1:1048576,B1:B2)"));
    }

    private static XLWorkbook CreateNumberWorkbook()
    {
        var wb = new XLWorkbook();
        wb.AddWorksheet().Cell("A1").InsertData(new[] { ("x", 0, 0), ("y", 11, 21), ("z", 12, 22) });
        return wb;
    }

    private static XLWorkbook CreateLookupWorkbook(LoadOptions options = null)
    {
        var wb = new XLWorkbook(options ?? new LoadOptions());
        var ws = wb.AddWorksheet();
        for (var i = 1; i <= 3; i++)
        {
            ws.Cell(i, 1).Value = i;
            ws.Cell(i, 2).Value = i * 10;
            ws.Cell(1, 5 + i).Value = i;
            ws.Cell(2, 5 + i).Value = i * 10;
        }

        ws.Cell("C1").Value = "c";
        ws.Cell("F3").Value = "c";
        ws.Cell("E1").Value = 1;
        ws.Cell("E2").Value = 2;
        return wb;
    }
}
