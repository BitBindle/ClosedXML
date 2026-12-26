using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The rows after the last used row have the same items, so a formula for each item calculates only one of them.
/// </summary>
[TestFixture]
internal class RepeatedRowTests
{
    /// <summary>
    /// The memory for approximately 20,000 items. A full column has 1,048,576 rows.
    /// </summary>
    private const long MaxBytes = 500_000;

    [TestCase("VLOOKUP(\"b\",IF({1,0},B:B,A:A),2,FALSE)", 20)]
    [TestCase("SUM((A:A>10)*A:A)", 50)]
    [TestCase("SUM(IF(A:A>10,A:A))", 50)]
    [TestCase("SUM(-A:A)", -60)]
    [TestCase("SUM(LEN(B:B))", 3)]
    [TestCase("SUMPRODUCT((A:A>10)*(B:B=\"c\"))", 1)]
    [TestCase("LOOKUP(2,1/(B:B<>\"\"),A:A)", 30)]
    // The rows without a value also have a result.
    [TestCase("SUM(--(A:A<5))", XLHelper.MaxRowNumber - 3)]
    [TestCase("SUM(IF(A:A=\"\",1,2))", XLHelper.MaxRowNumber + 3)]
    [TestCase("COUNT(A:A*1)", XLHelper.MaxRowNumber)]
    [TestCase("INDEX(A:A+1,1048576)", 1)]
    [TestCase("INDEX(A:A+1,4)", 1)]
    [TestCase("INDEX(IF({1,0},A:A,7),1048576,2)", 7)]
    [TestCase("INDEX(IF(A:A+1>1,A:A*2,5),3)", 60)]
    [TestCase("INDEX(IF(A:A+1>1,A:A*2,5),4)", 5)]
    [TestCase("SUM(DROP(A:A+1,2))", XLHelper.MaxRowNumber - 2 + 30)]
    [TestCase("MATCH(1,IF(A:A=\"\",1),0)", 4)]
    [TestCase("COUNTA(A:A&\"\")", XLHelper.MaxRowNumber)]
    // A smaller array has #N/A after its last row.
    [TestCase("SUM(--ISNA(A:A+{1;2}))", XLHelper.MaxRowNumber - 2)]
    [TestCase("SUM(--ISNA(IF(A:A<>0,A1:A2)))", 1)]
    [Issue("389")]
    public void Formula_with_full_column_needs_memory_only_for_used_rows(string formula, double expected)
    {
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = MaxBytes });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { (10, "a"), (20, "b"), (30, "c") });
        ws.Range("D1:D1").FormulaArrayA1 = formula;

        Assert.AreEqual(expected, ws.Cell("D1").Value.GetNumber());
    }

    [Test]
    [Issue("389")]
    public void Sheet_without_values_has_result_for_each_row()
    {
        using var wb = new XLWorkbook(new LoadOptions { MaxCalculationMemoryBytes = MaxBytes });
        wb.AddWorksheet("Empty");
        var ws = wb.AddWorksheet();
        ws.Range("D1:D1").FormulaArrayA1 = "SUM(Empty!A:B+1)";

        Assert.AreEqual(2 * XLHelper.MaxRowNumber, ws.Cell("D1").Value.GetNumber());
    }

    [TestCase("SUM(C:C*2)")]
    [TestCase("SUM(IF(C:C>0,C:C*2))")]
    [Issue("389")]
    public void Calculation_of_cell_can_add_used_rows(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A1").FormulaArrayA1 = formula;
        ws.Cell("C1").SetDynamicFormulaA1("SEQUENCE(50)");

        Assert.AreEqual(2550, ws.Cell("A1").Value.GetNumber());
    }

    [TestCase("SUM(C:C*2)")]
    [TestCase("SUM(IF(C:C>0,C:C*2))")]
    [Issue("389")]
    public void Evaluation_uses_the_rows_of_a_spill_range_that_is_not_calculated(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("C1").SetDynamicFormulaA1("SEQUENCE(50)");

        Assert.AreEqual(2550, ws.Evaluate(formula));
    }

    [TestCase("ROWS(UNIQUE(RANDBETWEEN(A1:A100+0,1E9)))")]
    [TestCase("ROWS(UNIQUE(MAKEARRAY(A1:A100+1,1,LAMBDA(r,c,RAND()))))")]
    [Issue("389")]
    public void Each_row_has_its_own_random_number(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("D1:D1").FormulaArrayA1 = formula;

        Assert.Greater(ws.Cell("D1").Value.GetNumber(), 50);
    }

    [TestCase("SUM(A:BM*2)")]
    [TestCase("SUM(IF(A:BM>5,1))")]
    [Issue("389")]
    public void Array_with_too_many_items_is_an_error(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("BP1:BP1").FormulaArrayA1 = formula;

        Assert.AreEqual(XLError.NumberInvalid, ws.Cell("BP1").Value);
    }

    [Test]
    [Issue("389")]
    public void Views_of_array_have_repeated_row()
    {
        var array = new RepeatedLastRowArray(new ScalarValue[,] { { 1, 2 }, { 3, 4 }, { ScalarValue.Blank, ScalarValue.Blank } }, 10);
        var column = new SlicedArray(array, 0, 10, 0, 1);
        var row = new SlicedArray(array, 1, 1, 0, 2);

        AssertRepeatedRow(array, 2);
        AssertRepeatedRow(column, 2);
        AssertRepeatedRow(new SlicedArray(array, 1, 5, 1, 1), 1);
        AssertRepeatedRow(new SlicedArray(array, 5, 5, 0, 2), 0);
        AssertRepeatedRow(column.Broadcast(10, 3), 2);
        AssertRepeatedRow(column.Broadcast(12, 3), 10);
        AssertRepeatedRow(row.Broadcast(12, 2), 0);
        AssertRepeatedRow(array.Broadcast(12, 2), 10);
        AssertRepeatedRow(array.Broadcast(10, 4), 2);
        AssertRepeatedRow(new ScalarArray(5, 2, 4), 0);
        AssertRepeatedRow(new ConstArray(new ScalarValue[,] { { 1 }, { 1 } }), 2);

        Assert.AreEqual(2, array.UsedHeight);
        Assert.AreEqual(10, new RepeatedLastRowArray(new ScalarValue[,] { { 1 }, { 0 } }, 10).UsedHeight);
        Assert.Throws<System.IndexOutOfRangeException>(() => _ = array[10, 0]);
    }

    private static void AssertRepeatedRow(Array array, int distinctHeight)
    {
        Assert.AreEqual(distinctHeight, array.DistinctHeight);
        for (var row = distinctHeight + 1; row < array.Height; ++row)
            Assert.AreEqual(GetRow(distinctHeight), GetRow(row));

        ScalarValue[] GetRow(int row) => Enumerable.Range(0, array.Width).Select(column => array[row, column]).ToArray();
    }
}
