using System.Diagnostics;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Visitors;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests of the operators <c>.:.</c>, <c>.:</c> and <c>:.</c>. The expected values are recorded results of
/// Excel 365. The values with a second reference operator have no record.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("338")]
public class TrimmedRangeTests
{
    [TestCase("ROWS(A1:.A10)", "A1,A2,A3", 3)]
    [TestCase("ROWS(A1:.A10)", "A1,A5", 5)]
    [TestCase("ROWS(A1.:A10)", "A2,A3", 9)]
    [TestCase("ROWS(A1.:.A10)", "A2,A3", 2)]
    [TestCase("ROWS(A:.A)", "A1,A2,A3", 3)]
    [TestCase("ROWS(A:.B)", "A1,B4", 4)]
    [TestCase("ROWS(A.:A)", "A2,A3", 1048575)]
    [TestCase("ROWS(A.:.A)", "A2,A3", 2)]
    [TestCase("COLUMNS(A1:.E1)", "A1,B1,C1", 3)]
    [TestCase("COLUMNS(1:.1)", "A1,C1", 3)]
    [TestCase("ROWS(A1:.C10)*10+COLUMNS(A1:.C10)", "A1,B2", 22)]
    [TestCase("SUM(A1:.A10)", "A1,A2,A3", 3)]
    [TestCase("SUM(A1.:.A10)", "A2,A3", 2)]
    [TestCase("ROWS(A1.:.A10:B4)", "A2,A3", 3)]
    [TestCase("SUM(A1:.A10 A2:A9)", "A1,A3", 1)]
    [TestCase("ROWS(Sheet2!A1:.A10)", "A1,A2", 2)]
    public void Operator_removes_blank_edges(string formula, string cells, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var valueSheet = formula.Contains("Sheet2") ? wb.AddWorksheet("Sheet2") : ws;
        foreach (var cell in cells.Split(','))
            valueSheet.Cell(cell).Value = 1;

        ws.Cell("Z2").FormulaA1 = formula;

        Assert.AreEqual(expected, ws.Cell("Z2").Value);
        Assert.AreEqual(expected, ws.Evaluate(formula, "Z2"));
    }

    [Test]
    public void Range_without_values_is_an_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        Assert.AreEqual(XLError.CellReference, ws.Evaluate("ROWS(A1:.A10)"));
    }

    [Test]
    public void Cell_with_an_empty_text_is_not_blank()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").FormulaA1 = "\"\"";

        Assert.AreEqual(2, ws.Evaluate("ROWS(A1:.A10)"));
    }

    [Test]
    public void New_value_changes_the_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("C1").FormulaA1 = "ROWS(A1:.A10)";
        Assert.AreEqual(1, ws.Cell("C1").Value);

        ws.Cell("A7").Value = 1;

        Assert.AreEqual(7, ws.Cell("C1").Value);
    }

    [TestCase("SUM(A1.:.A10)", "SUM(_xlfn._TRO_ALL(A1:A10))")]
    [TestCase("SUM($A.:$B)+1:.$3", "SUM(_xlfn._TRO_LEADING($A:$B))+_xlfn._TRO_TRAILING(1:$3)")]
    [TestCase("SUM('My ''A'' Sheet'!A1:.A10,[1]Other!B1:.B2)", "SUM(_xlfn._TRO_TRAILING('My ''A'' Sheet'!A1:A10),_xlfn._TRO_TRAILING([1]Other!B1:B2))")]
    [TestCase("SUM(@A1:.A9 B1:B2)", "SUM(@_xlfn._TRO_TRAILING(A1:A9) B1:B2)")]
    [TestCase("SUM(_TRO_ALL(A1:A3))", "SUM(_xlfn._TRO_ALL(A1:A3))")]
    [TestCase("SUM(A1:.A3:B4)", "SUM(_xlfn._TRO_TRAILING(A1:A3):B4)")]
    [TestCase("\"A1:.A3\"&A1:.A3", "\"A1:.A3\"&_xlfn._TRO_TRAILING(A1:A3)")]
    // These texts are not an operator between two cells, two columns or two rows.
    [TestCase("\"A1:.A3\"", "\"A1:.A3\"")]
    [TestCase("'A1.:.A3'!A1", "'A1.:.A3'!A1")]
    [TestCase("SUM(T[A1:.A3])", "SUM(T[A1:.A3])")]
    [TestCase("SUM(T[[A1:.A3]:['[B1.:.B3]])", "SUM(T[[A1:.A3]:['[B1.:.B3]])")]
    [TestCase("SUM(A1:.B)", "SUM(A1:.B)")]
    [TestCase("SUM(XFE1:.XFE2)", "SUM(XFE1:.XFE2)")]
    [TestCase("SUM(A1:.INDEX(B1:B3,1))", "SUM(A1:.INDEX(B1:B3,1))")]
    [TestCase("SUM(A1:A3:.A5)", "SUM(A1:A3:.A5)")]
    [TestCase("SUM(A1:.A3:.A5)", "SUM(A1:.A3:.A5)")]
    [TestCase("SUM(1:.3.:.5)", "SUM(1:.3.:.5)")]
    [TestCase("SUM(A1:.A3:B4:.C5)", "SUM(A1:.A3:B4:.C5)")]
    [TestCase("SUM(A1:.A3:B4.:C5)", "SUM(A1:.A3:B4.:C5)")]
    [TestCase("SUM(Sheet1!A1:.Sheet1!A3)", "SUM(Sheet1!A1:.Sheet1!A3)")]
    [TestCase("SUM(A1:.C1#)", "SUM(A1:.C1#)")]
    [TestCase("SUM(A1:.C10#)", "SUM(A1:.C10#)")]
    public void Formula_gets_the_function_of_the_operator(string formula, string expected)
    {
        Assert.AreEqual(expected, FormulaTransformation.FixFutureFunctions(formula, "Sheet1", new Point(1, 1)));
    }

    [TestCase("SUM(_xlfn._TRO_ALL(a1:A10))", "=SUM(A1.:.A10)")]
    [TestCase("SUM(_xlfn._TRO_LEADING($A:$B))", "=SUM($A.:$B)")]
    [TestCase("SUM(_xlfn._TRO_TRAILING('My Sheet'!1:3))", "=SUM('My Sheet'!1:.3)")]
    [TestCase("LEN(\"_TRO_ALL(A1:A3)\")+ROWS(_xlfn._TRO_ALL(B1:B3))", "=LEN(\"_TRO_ALL(A1:A3)\")+ROWS(B1.:.B3)")]
    [TestCase("SUM(_xlfn._TRO_ALL(name))", "=SUM(_TRO_ALL(name))")]
    [TestCase("SUM(_xlfn._TRO_ALL(A1:A3 A2:B9))", "=SUM(_TRO_ALL(A1:A3 A2:B9))")]
    public void Text_for_the_user_has_the_operator(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.AddWorksheet("My Sheet");
        ws.Cell("H1").FormulaA1 = formula;

        Assert.AreEqual(expected, ws.Evaluate("FORMULATEXT(H1)"));
    }

    [Test]
    public void File_keeps_the_function()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A2").Value = 5;
            ws.Cell("C1").FormulaA1 = "SUM(A1.:.A10)";
            wb.DefinedNames.Add("Values", "Sheet1!$A$1:.$A$10");
            ws.Cell("C2").FormulaA1 = "ROWS(Values)";
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var loadedSheet = loaded.Worksheet(1);
        loaded.RecalculateAllFormulas();

        Assert.AreEqual("SUM(_xlfn._TRO_ALL(A1:A10))", loadedSheet.Cell("C1").FormulaA1);
        Assert.AreEqual("_xlfn._TRO_TRAILING(Sheet1!$A$1:$A$10)", loaded.DefinedName("Values")!.RefersTo);
        Assert.AreEqual(5, loadedSheet.Cell("C1").Value);
        Assert.AreEqual(2, loadedSheet.Cell("C2").Value);
    }

    [Test]
    public void Replacement_of_a_long_formula_has_linear_time()
    {
        // Each start of a name of a sheet and each bracket has no end.
        // With a quadratic time, one of these texts needs more than one minute.
        var stopwatch = Stopwatch.StartNew();
        foreach (var part in new[] { "\"", "'", "[", "['", "[[", "[]'", "A.", "''", "A1:", "'A", "_TRO_ALL(", "_TRO_ALL('" })
        {
            var formula = string.Concat(Enumerable.Repeat(part, 250_000)) + ".:";

            Assert.AreEqual(formula, TrimmedRange.ReplaceOperators(formula));
            Assert.AreEqual(formula, TrimmedRange.RestoreOperators(formula));
        }

        Assert.Less(stopwatch.Elapsed.TotalSeconds, 30);
    }
}
