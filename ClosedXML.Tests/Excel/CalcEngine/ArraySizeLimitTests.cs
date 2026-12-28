using System;
using System.Globalization;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Exceptions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
public class ArraySizeLimitTests
{
    /// <summary>
    /// .NET can't create an array for all cells of a sheet. Such an operation must not stop the calculation of the other cells.
    /// </summary>
    [TestCase("ROWS(Sheet1!B:C&Sheet1!1:2)")]
    [TestCase("SUM(Sheet1!B:C+Sheet1!1:2)")]
    [TestCase("SUM(Sheet1!1:1048576*2)")]
    [TestCase("SUM(2*Sheet1!1:1048576)")]
    [TestCase("SUM(-Sheet1!1:1048576)")]
    [TestCase("SUM(Sheet1!1:1048576%)")]
    [TestCase("SUM(LEN(Sheet1!1:1048576))")]
    [TestCase("SUM(LEN(TEXT(Sheet1!1:1048576,\"0 1/8\")))")]
    [TestCase("SUM(LEN(TEXT(1,Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(VALUE(Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(TIMEVALUE(Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(DATEVALUE(Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(NUMBERVALUE(Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(NUMBERVALUE(\"1\",Sheet1!1:1048576,Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(FIXED(Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(DOLLAR(Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(DECIMAL(Sheet1!1:1048576,16)))")]
    [TestCase("SUM(LEN(ADDRESS(Sheet1!1:1048576,1)))")]
    [TestCase("SUM(LEN(ADDRESS(1,1,1,TRUE,Sheet1!1:1048576)))")]
    [TestCase("SUM(LEN(FORMULATEXT(Sheet1!1:1048576)))")]
    [TestCase("SUM(N(TRANSPOSE(Sheet1!1:1048576)))")]
    [TestCase("SUM(Sheet1!A:BM*1)")]
    [TestCase("SUM(LEN(T(TRANSPOSE(Sheet1!1:1048576))))")]
    [TestCase("ROWS(SORT(Sheet1!1:1048576,COLUMN(Sheet1!1:1)))")]
    [TestCase("ROWS(SORT(Sheet1!A:BM,SEQUENCE(1,65)))")]
    [TestCase("IFERROR(MAX(LEN(Sheet1!1:1048576)),0)+IF(ISNA(LEN(Sheet1!1:1048576)),0,MDETERM(Sheet1!A:BM))")]
    [TestCase("MDETERM(Sheet1!1:1048576)")]
    [TestCase("MINVERSE(Sheet1!1:1048576)")]
    [TestCase("MMULT(Sheet1!1:1048576,1)")]
    [TestCase("MMULT(ROW(Sheet1!A:A),COLUMN(Sheet1!1:1))")]
    [TestCase("XNPV(0.1,Sheet1!1:1048576,Sheet1!1:1048576)")]
    [TestCase("XNPV(0.1,1,TRANSPOSE(Sheet1!1:1048576))")]
    [TestCase("XIRR(Sheet1!1:1048576,1)")]
    [Issue("327")]
    public void Too_large_array_is_number_error(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E5").Value = 5;
        var other = wb.AddWorksheet();
        other.Cell("A1").SetDynamicFormulaA1(formula);
        other.Cell("A2").FormulaA1 = "Sheet1!E5+1";

        wb.RecalculateAllFormulas();

        Assert.AreEqual(XLError.NumberInvalid, other.Cell("A1").Value);
        Assert.AreEqual(6, other.Cell("A2").Value);
    }

    [TestCase("MDETERM(Sheet1!1:1048576)")]
    [TestCase("MMULT(Sheet1!1:1048576,1)")]
    [TestCase("SUMPRODUCT(LEN(Sheet1!1:1048576))")]
    [Issue("327")]
    public void Too_large_array_is_number_error_in_normal_formula(string formula)
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet();
        var cell = wb.AddWorksheet().Cell("A1");
        cell.FormulaA1 = formula;

        Assert.AreEqual(XLError.NumberInvalid, cell.Value);
    }

    [Test]
    [Issue("327")]
    public void Too_large_result_of_evaluation_is_number_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        Assert.AreEqual(XLError.NumberInvalid, ws.EvaluateFormula("TRANSPOSE(1:1048576)").Value);
    }

    [Test]
    [Issue("327")]
    public void Cancellation_stops_copy_of_evaluated_array()
    {
        using var source = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = source.Token });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        source.CancelAfter(TimeSpan.FromMilliseconds(50));

        // The array is a view of the cells, so the copy is the only long step.
        Assert.Throws<OperationCanceledException>(() => ws.EvaluateFormula("TRANSPOSE(A:T)"));
    }

    [Test]
    [Issue("327")]
    public void Allocation_of_too_large_array_throws_exception_of_function()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        var ctx = new CalcContext(ws.Workbook.CalcEngine, CultureInfo.InvariantCulture, ws.Workbook, ws, null);

        Assert.Throws<ArrayTooLargeException>(() => ctx.AllocateArray<int>(ClosedXML.Excel.CalcEngine.Array.MaxItems + 1));
        Assert.Throws<ArrayTooLargeException>(() => ctx.AllocateArray<int>(XLHelper.MaxRowNumber, 65));
    }

    /// <summary>
    /// The functions read only the cells with a value.
    /// </summary>
    [TestCase("AND(Sheet1!1:1048576)", true)]
    [TestCase("OR(Sheet1!1:1048576)", true)]
    [TestCase("XOR(Sheet1!1:1048576)", false)]
    [TestCase("AND(TRANSPOSE(Sheet1!B:XFD))", true)]
    [Issue("327")]
    public void Logical_function_reads_full_sheet(string formula, bool expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E5").Value = 5;
        ws.Cell("A1048576").FormulaA1 = "E5=5";
        ws.Cell("A7").Value = "text";
        var cell = wb.AddWorksheet().Cell("A1");
        cell.AsRange().FormulaArrayA1 = formula;

        Assert.AreEqual(expected, cell.Value);
    }

    [TestCase("XOR(TRANSPOSE(Data!1:1048576))")]
    [TestCase("SUM(B:K*1)")]
    [TestCase("SUM(-B:K)")]
    [TestCase("SUM(LEN(B:K))")]
    [TestCase("SUM(BETA.INV(TRANSPOSE(ROW(A:A))/1048577,1E6,1E6))")]
    [TestCase("XNPV(0.1,Data!A:J,Data!A:J)")]
    [Issue("327")]
    public void Cancellation_stops_operation_on_large_array(string formula)
    {
        using var source = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = source.Token });
        var cell = wb.AddWorksheet().Cell("A1");
        wb.AddWorksheet("Data").Cell("XFD1048576").Value = 2;
        cell.SetDynamicFormulaA1(formula);
        source.CancelAfter(TimeSpan.FromMilliseconds(50));

        Assert.Throws<OperationCanceledException>(() => _ = cell.Value);
    }

    /// <summary>
    /// A sum of an operation on full columns is a usual formula, so the limit must not stop it.
    /// </summary>
    [TestCase("SUM((A:C=\"x\")*(A:C<>1))", 2)]
    [TestCase("SUMPRODUCT(--(A:B=\"x\"))", 1)]
    [TestCase("SUM(MMULT(ROW(A1:A9),COLUMN(A1:B1)))", 135)]
    [Issue("327")]
    public void Array_of_full_columns_has_values(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B2").Value = "x";
        ws.Cell("C1048576").Value = "x";
        var cell = ws.Cell("E1").SetDynamicFormulaA1(formula);

        Assert.AreEqual(expected, cell.Value);
    }
}
