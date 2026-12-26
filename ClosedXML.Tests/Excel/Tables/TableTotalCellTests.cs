using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests for the content of the totals cells and the totals of the fields. The content of the cell is the total of the field.
/// </summary>
[TestFixture]
public class TableTotalCellTests
{
    [TestCase("Q1: Sales", "[Q1: Sales]")]
    [TestCase("10:30", "[10:30]")]
    [TestCase(" ", "#REF!")]
    [Issue("230")]
    public void Total_with_a_function_uses_each_new_result_of_a_header_formula(string result, string expectedReference)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        var ws = table.Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        wb.RecalculateAllFormulas();

        ws.Cell("K1").Value = result;
        wb.RecalculateAllFormulas();
        StringAssert.EndsWith(expectedReference + ")", ws.Cell("A5").FormulaA1);
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field(0).TotalsRowFunction);

        // The name from the user gives the same formula.
        using var otherWb = new XLWorkbook();
        var otherTable = CreateTableWithTotals(otherWb);
        otherTable.Field("A").Name = result;
        Assert.AreEqual(ws.Cell("A5").FormulaA1, otherTable.Worksheet.Cell("A5").FormulaA1);

        ws.Cell("K1").Value = "A";
        wb.RecalculateAllFormulas();
        Assert.AreEqual("SUBTOTAL(109,[A])", ws.Cell("A5").FormulaA1);
        Assert.False(ws.Cell("A5").NeedsRecalculation);
        Assert.AreEqual((XLTotalsRowFunction.Sum, (XLCellValue)6), (table.Field("A").TotalsRowFunction, ws.Cell("A5").Value));
    }

    [Test]
    [Issue("230")]
    public void Total_uses_its_own_column_when_the_names_of_other_columns_are_in_its_name()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        var ws = table.Worksheet;
        ws.Cell("K1").Value = "x";
        ws.Cell("B1").FormulaA1 = "K1";
        wb.RecalculateAllFormulas();
        table.Field("A").Name = "x:y";

        ws.Cell("K1").Value = "z";
        wb.RecalculateAllFormulas();

        Assert.AreEqual(("SUBTOTAL(109,[x:y])", "SUBTOTAL(109,[z])"), (ws.Cell("A5").FormulaA1, ws.Cell("B5").FormulaA1));
        table.Field(0).Name = "A";
        Assert.AreEqual(("SUBTOTAL(109,[A])", (XLCellValue)6), (ws.Cell("A5").FormulaA1, ws.Cell("A5").Value));
    }

    [Test]
    [Issue("230")]
    public void New_result_of_a_header_formula_keeps_the_formula_of_the_user([Values("x:y", "z")] string result)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        var ws = table.Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        ws.Cell("A5").FormulaA1 = "MAX(A2:A4)";
        wb.RecalculateAllFormulas();

        ws.Cell("K1").Value = result;
        wb.RecalculateAllFormulas();

        Assert.AreEqual(("MAX(A2:A4)", XLTotalsRowFunction.Custom), (ws.Cell("A5").FormulaA1, table.Field(0).TotalsRowFunction));
        Assert.AreEqual((XLCellValue)3, ws.Cell("A5").Value);
    }

    [Test]
    [Issue("230")]
    public void First_read_gives_the_error_of_a_reference_that_cannot_have_the_new_name([Values] bool recalculatesAll)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        var otherSheet = wb.AddWorksheet();
        var otherTable = otherSheet.Cell("A1").InsertData(new object[] { "C", 7 }).CreateTable("Other");
        otherSheet.Cell("A1").FormulaA1 = "IF(ISERROR(S!F1),\"p:q\",\"C\")";
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(Other[C])";
        wb.RecalculateAllFormulas();
        Assert.AreEqual(((XLCellValue)6, (XLCellValue)7), (ws.Cell("F1").CachedValue, ws.Cell("F2").CachedValue));

        ws.Cell("K1").Value = "x:y";
        if (recalculatesAll)
            wb.RecalculateAllFormulas();
        else
            Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("F1").Value);

        // The new name of the first table also changes a name of the second table.
        Assert.False(ws.Cells("F1:F2").Any(cell => cell.NeedsRecalculation));
        Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("F1").CachedValue);
        Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("F2").CachedValue);
        Assert.AreEqual("p:q", otherTable.Field(0).Name);
    }

    [Test]
    [Issue("230")]
    public void Recalculation_with_collections_adds_each_failed_cell_and_each_record_one_time()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "F2+F1";
        ws.Cell("F3").FormulaA1 = "UPPER(\"i\")&IFERROR(T[[#Headers],[A]],1)";
        wb.RecalculateAllFormulas([]);

        ws.Cell("K1").Value = "x:y";
        var failed = new List<IXLCell>();
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(failed, records);

        Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("F1").CachedValue);
        CollectionAssert.AreEqual(new[] { "F2" }, failed.Select(cell => cell.Address.ToString()));
        CollectionAssert.AreEqual(new[] { "F3" }, records.Select(record => record.Cell.Address.ToString()));
    }

    [Test]
    [Issue("230")]
    public void Recalculation_with_collections_uses_the_last_result_of_each_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";

        // The first pass fails, because the cell is in a cycle. Then the reference becomes an error, and the formula has a value.
        ws.Cell("F1").FormulaA1 = "IF(ISNUMBER(SUM(T[A])),INDIRECT(\"F1\"),1)";
        ws.Cell("F2").FormulaA1 = "UPPER(\"i\"&T[[#Headers],[A]])";
        wb.RecalculateAllFormulas([]);

        ws.Cell("K1").Value = "x:y";
        var failed = new List<IXLCell>();
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(failed, records);

        Assert.AreEqual(((XLCellValue)1, (XLCellValue)XLError.CellReference), (ws.Cell("F1").CachedValue, ws.Cell("F2").CachedValue));
        CollectionAssert.IsEmpty(failed);
        CollectionAssert.IsEmpty(records);
    }

    [Test]
    [Issue("230")]
    public void Recalculation_with_collections_uses_the_last_result_of_an_array_formula([Values] bool isReadFirst)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        if (isReadFirst)
            ws.Cell("F1").FormulaA1 = "H1";

        // The first pass fails, because the array formula is in a cycle. Then the reference becomes an error.
        ws.Range("G1:H1").FormulaArrayA1 = "IF(ISNUMBER(SUM(T[A])),INDIRECT(\"H1\"),1)";
        if (!isReadFirst)
            ws.Cell("F1").FormulaA1 = "H1";

        wb.RecalculateAllFormulas([]);

        ws.Cell("K1").Value = "x:y";
        var failed = new List<IXLCell>();
        wb.RecalculateAllFormulas(failed);

        Assert.AreEqual(((XLCellValue)1, (XLCellValue)1), (ws.Cell("G1").CachedValue, ws.Cell("F1").CachedValue));
        CollectionAssert.IsEmpty(failed);
    }

    [Test]
    [Issue("230")]
    public void Text_of_a_formula_has_the_new_field_name([Values] bool isCalculatedName, [Values] bool recalculatesAll)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("K1").Value = "A";
        if (isCalculatedName)
            ws.Cell("A1").FormulaA1 = "K1";

        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "FORMULATEXT(F1)";
        ws.Cell("F3").FormulaA1 = "F2&\"!\"";
        wb.RecalculateAllFormulas();
        Assert.AreEqual((XLCellValue)"=SUM(T[A])", ws.Cell("F2").Value);

        if (isCalculatedName)
            ws.Cell("K1").Value = "Z";
        else
            table.Field("A").Name = "Z";

        if (recalculatesAll)
            wb.RecalculateAllFormulas();

        // The read of the header cell calculates the name of the field.
        Assert.AreEqual((XLCellValue)"Z", ws.Cell("A1").Value);
        Assert.AreEqual(((XLCellValue)"=SUM(T[Z])", (XLCellValue)"=SUM(T[Z])!"), (ws.Cell("F2").Value, ws.Cell("F3").Value));
    }

    [Test]
    [Issue("230")]
    public void New_total_in_a_cell_of_an_array_formula_changes_the_totals_of_all_its_cells([Values] bool setsFunction)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;

        // A table does not accept an array formula with more than one cell, but a file can have one.
        ws.Tables.Remove("T");
        ws.Range("A5:B5").FormulaArrayA1 = "7";
        ws.Tables.Add(table);
        if (setsFunction)
            table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        else
            table.Field("A").TotalsRowLabel = "x";

        Assert.False(ws.Cell("B5").HasFormula);
        Assert.AreEqual(
            (setsFunction ? XLTotalsRowFunction.Sum : XLTotalsRowFunction.None, XLTotalsRowFunction.None),
            (table.Field("A").TotalsRowFunction, table.Field("B").TotalsRowFunction));
    }

    private static readonly TestCaseData[] FormulaWrites =
    [
        Write("A1 formula", ws => ws.Cell("B5").FormulaA1 = "MAX(B2:B4)"),
        Write("R1C1 formula", ws => ws.Cell("B5").FormulaR1C1 = "MAX(R[-3]C:R[-1]C)"),
        Write("dynamic formula", ws => ws.Cell("B5").SetDynamicFormulaA1("MAX(B2:B4)")),
        Write("array formula", ws => ws.Range("B5:B5").FormulaArrayA1 = "MAX(B2:B4)"),
        Write("formula of cells", ws => ws.Cells("B5").FormulaA1 = "MAX(B2:B4)"),
        Write("formula of a range", ws => ws.Range("B5:B5").FormulaA1 = "MAX(B2:B4)"),
        Write("copy", ws =>
        {
            ws.Cell("K5").FormulaA1 = "MAX(K2:K4)";
            ws.Cell("K5").CopyTo(ws.Cell("B5"));
        }),
        Write("formula after a delete of a column", ws =>
        {
            ws.Column(2).InsertColumnsBefore(1);
            ws.Column(2).Delete();
            ws.Cell("B5").FormulaA1 = "MAX(B2:B4)";
        }),
        Write("removed table", ws =>
        {
            ws.Tables.Remove("T");
            ws.Cell("B5").FormulaA1 = "MAX(B2:B4)";
        }),
    ];

    private static TestCaseData Write(string name, Action<IXLWorksheet> write) => new TestCaseData(write).SetArgDisplayNames(name);

    [TestCaseSource(nameof(FormulaWrites))]
    [Issue("230")]
    public void Formula_of_the_user_replaces_the_function(Action<IXLWorksheet> write)
    {
        foreach (var (operation, change, expectedCell) in new (string, Action<IXLTable>, string)[]
        {
            ("no operation", _ => { }, "B5"),
            ("fewer columns", table => table.Resize("A1:A5"), "B5"),
            ("different columns", table => table.Resize("A1:C5"), "B5"),
            ("fewer rows", table => table.Resize("A1:B3"), "B3"),
            ("more rows", table => table.Resize("A1:B7"), "B7"),
            ("hidden totals row", table => table.SetShowTotalsRow(false).SetShowTotalsRow(), "B5"),
            ("name of the field", table => table.Field("B").Name = "Z", "B5"),
            ("name of the table", table => table.Name = "Other", "B5"),
        })
        {
            using var wb = new XLWorkbook();
            var table = CreateTableWithTotals(wb);
            write(table.Worksheet);

            change(table);

            var cell = table.Worksheet.Cell(expectedCell);
            StringAssert.StartsWith("MAX(", cell.FormulaA1, operation);
            StringAssert.StartsWith("SUBTOTAL(109", table.Field("A").TotalsCell!.FormulaA1, operation);

            // A removed table reads its totals only before an operation that uses them.
            var usesTotals = operation is not ("no operation" or "name of the table");
            if (operation != "fewer columns" && (usesTotals || table.Worksheet.Tables.Any()))
                Assert.AreEqual(XLTotalsRowFunction.Custom, table.Field(1).TotalsRowFunction, operation);
        }
    }

    [TestCase("A1:A7", 7, 6)]
    [TestCase("A1:A5", 5, 6)]
    [TestCase("A1:A4", 5, 4)]
    [Issue("230")]
    public void Total_of_the_user_stays_when_the_table_loses_its_column(string range, int expectedRow, double expectedSum)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B", "C"), (3, 1, 7), (1, 2, 8), (2, 3, 9) }).CreateTable("T").SetShowTotalsRow();
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("B5").FormulaA1 = "MAX(B2:B4)";
        ws.Cell("C5").Value = "'label";

        table.Resize(range);

        Assert.AreEqual(("MAX(B2:B4)", "label"), (ws.Cell(expectedRow, 2).FormulaA1, ws.Cell(expectedRow, 3).GetText()));
        Assert.AreEqual((XLCellValue)expectedSum, table.Field("A").TotalsCell!.Value);
    }

    [TestCase("A1:B7", "A7", "C7")]
    [TestCase("A1:B3", "A3", "C5")]
    [TestCase("A1:B5", "A5", "C5")]
    [Issue("230")]
    public void Total_of_the_user_does_not_use_a_new_field_with_the_name_of_a_removed_column(string range, string totalsCell, string removedTotalsCell)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B", "C"), (3, 1, 7), (1, 2, 8), (2, 3, 9) }).CreateTable("T").SetShowTotalsRow();
        ws.Cell("A5").FormulaA1 = "SUM([C])";
        ws.Cell("C5").FormulaA1 = "MAX([C])+SUM( [B] )+SUM(T[A])";

        table.Resize(range);

        Assert.AreEqual("SUM(#REF!)", ws.Cell(totalsCell).FormulaA1);
        Assert.AreEqual("MAX(#REF!)+SUM( T[B] )+SUM(T[A])", ws.Cell(removedTotalsCell).FormulaA1);

        table.Field("B").Name = "C";
        Assert.AreEqual(("SUM(#REF!)", (XLCellValue)XLError.CellReference), (ws.Cell(totalsCell).FormulaA1, ws.Cell(totalsCell).Value));
        Assert.AreEqual("MAX(#REF!)+SUM( T[C] )+SUM(T[A])", ws.Cell(removedTotalsCell).FormulaA1);
    }

    [TestCase("A1:A7", "B7")]
    [TestCase("A1:A5", "B5")]
    [TestCase("A1:A4", "B5")]
    [Issue("230")]
    public void Total_of_the_user_has_its_table_and_its_type_when_the_table_loses_its_column(string range, string totalsCell)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2), (2, 3) }).CreateTable("T").SetShowTotalsRow();
        ws.Range("B5:B5").FormulaArrayA1 = "MAX([A])";

        table.Resize(range);

        var cell = ws.Cell(totalsCell);
        Assert.AreEqual(("MAX(T[A])", true, (XLCellValue)3), (cell.FormulaA1, cell.HasArrayFormula, cell.Value));
    }

    [Test]
    [Issue("230")]
    public void Totals_row_of_a_removed_table_uses_a_new_result_of_a_header_formula()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb).SetShowTotalsRow(false);
        var ws = table.Worksheet;
        ws.Tables.Remove("T");
        ws.Cell("A1").FormulaA1 = "\"n\"";
        wb.RecalculateAllFormulas();

        table.ShowTotalsRow = true;

        Assert.AreEqual(("SUBTOTAL(109,[n])", XLTotalsRowFunction.Sum), (ws.Cell("A5").FormulaA1, table.Field(0).TotalsRowFunction));
    }

    [Test]
    [Issue("230")]
    public void Total_keeps_its_column_after_a_shift_and_a_rename([Values(" z", "Q1: Sales")] string name)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        var ws = table.Worksheet;
        table.Field("B").Name = name;
        var column = ws.Cell("B5").FormulaA1.Split(',')[1].TrimStart('T');
        ws.Cell("F1").FormulaA1 = $"SUM(T{column}";

        ws.Column(2).InsertColumnsBefore(1);
        ws.Column(2).Delete();
        ws.Row(1).InsertRowsAbove(1);
        ws.Name = "New name";
        wb.AddWorksheet("Removed").Delete();
        Assert.AreEqual($"SUM(T{column}", ws.Cell("F2").FormulaA1);
        if (name == " z")
            Assert.AreEqual((XLCellValue)6, ws.Cell("F2").Value);

        table.Name = "Other";

        StringAssert.EndsWith(column, ws.Cell("B6").FormulaA1);
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field(1).TotalsRowFunction);
        if (name == " z")
            Assert.AreEqual((XLCellValue)6, ws.Cell("B6").Value);
    }

    [Test]
    [Issue("230")]
    public void Formula_in_the_totals_cell_of_a_new_column_stays()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        table.Worksheet.Cell("C5").FormulaA1 = "MAX(A2:B4)";
        table.Worksheet.Cell("D5").Value = 5;

        table.Resize("A1:D5");

        Assert.AreEqual(("MAX(A2:B4)", XLTotalsRowFunction.Custom), (table.Worksheet.Cell("C5").FormulaA1, table.Field(2).TotalsRowFunction));
        Assert.AreEqual("5", table.Field(3).TotalsRowLabel);
    }

    [TestCase("SUBTOTAL(104,[B])", XLTotalsRowFunction.Maximum)]
    [TestCase("subtotal(104,t[b])", XLTotalsRowFunction.Maximum)]
    [TestCase("SUBTOTAL(104,[A])", XLTotalsRowFunction.Custom)]
    [TestCase("SUBTOTAL(111,[B])", XLTotalsRowFunction.Custom)]
    [TestCase("SUBTOTAL(9,[B])", XLTotalsRowFunction.Custom)]
    [TestCase("SUBTOTAL(9)", XLTotalsRowFunction.Custom)]
    [Issue("230")]
    public void Formula_of_a_function_sets_the_function(string formula, XLTotalsRowFunction expected)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);

        table.Worksheet.Cell("B5").FormulaA1 = formula;

        Assert.AreEqual((expected, formula), (table.Field("B").TotalsRowFunction, table.Worksheet.Cell("B5").FormulaA1));
    }

    [Test]
    [Issue("230")]
    public void Formula_of_the_user_goes_to_the_file_and_to_the_copies()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTableWithTotals(wb).Worksheet;
        ws.Cell("B5").FormulaA1 = "MAX(B2:B4)";
        ws.CopyTo("Copy");

        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        using var loaded = new XLWorkbook(ms);
        foreach (var sheet in loaded.Worksheets.Concat(wb.Worksheets))
        {
            var field = sheet.Tables.Single().Field("B");
            Assert.AreEqual((XLTotalsRowFunction.Custom, "MAX(B2:B4)"), (field.TotalsRowFunction, field.TotalsCell!.FormulaA1), sheet.Name);
        }
    }

    private static readonly TestCaseData[] Removals =
    [
        Write("value", ws => ws.Cell("B5").Value = "text"),
        Write("empty formula", ws => ws.Cell("B5").FormulaA1 = ""),
        Write("empty dynamic formula", ws => ws.Cell("B5").SetDynamicFormulaA1(null)),
        Write("clear", ws => ws.Cell("B5").Clear()),
        Write("delete and shift up", ws => ws.Cell("B5").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        Write("delete and shift left", ws => ws.Cell("B5").Delete(XLShiftDeletedCells.ShiftCellsLeft)),
        Write("insert above", ws => ws.Cell("B5").InsertCellsAbove(1)),
        Write("insert before", ws => ws.Cell("B5").InsertCellsBefore(1)),
    ];

    [TestCaseSource(nameof(Removals))]
    [Issue("230")]
    public void Total_without_its_formula_in_the_cell_has_no_function(Action<IXLWorksheet> remove)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        table.Worksheet.Cell("A6").Value = "below";

        remove(table.Worksheet);

        Assert.AreEqual(XLTotalsRowFunction.None, table.Field("B").TotalsRowFunction);
        table.Name = "Other";
        Assert.False(table.Worksheet.Cell("B5").HasFormula);
        Assert.AreEqual("SUBTOTAL(109,[A])", table.Worksheet.Cell("A5").FormulaA1);
    }

    [Test]
    [Issue("230")]
    public void Shift_of_a_part_of_the_table_moves_a_formula_to_a_totals_cell()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);
        table.Worksheet.Cell("B6").FormulaA1 = "MAX(B2:B3)";

        table.Worksheet.Cell("B3").Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual(("MAX(B2)", XLTotalsRowFunction.Custom), (table.Worksheet.Cell("B5").FormulaA1, table.Field("B").TotalsRowFunction));
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("A").TotalsRowFunction);
    }

    private static readonly TestCaseData[] HeaderShifts =
    [
        Shift("delete and shift up", ws => ws.Cell("A1").Delete(XLShiftDeletedCells.ShiftCellsUp), "3", "B", "C"),
        Shift("delete and shift left", ws => ws.Cell("A1").Delete(XLShiftDeletedCells.ShiftCellsLeft), "B", "C", "x"),
        Shift("delete of two cells", ws => ws.Range("A1:B1").Delete(XLShiftDeletedCells.ShiftCellsLeft), "C", "x", "Column3"),
        Shift("insert above", ws => ws.Cell("B1").InsertCellsAbove(1), "A", "Column2", "C"),
        Shift("insert before", ws => ws.Cell("B1").InsertCellsBefore(1), "A", "Column2", "B"),
        Shift("equal name", ws =>
        {
            ws.Cell("D1").Value = "B";
            ws.Cell("C1").Delete(XLShiftDeletedCells.ShiftCellsLeft);
        }, "A", "B", "B2"),
    ];

    private static TestCaseData Shift(string name, Action<IXLWorksheet> shift, params string[] expected) => new TestCaseData(shift, expected).SetArgDisplayNames(name);

    [TestCaseSource(nameof(HeaderShifts))]
    [Issue("230")]
    public void Shift_of_a_part_of_the_header_row_gives_the_fields_the_new_texts(Action<IXLWorksheet> shift, string[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B", "C"), (3, 10, 100), (1, 20, 200) }).CreateTable("T");
        ws.Cell("D1").Value = "x";
        var otherSheet = wb.AddWorksheet();
        for (var i = 0; i < 3; ++i)
            otherSheet.Cell(i + 1, 1).FormulaA1 = $"COLUMN(T[{"ABC"[i]}])";

        shift(ws);

        CollectionAssert.AreEqual(expected, table.Fields.Select(field => field.Name));
        CollectionAssert.AreEqual(expected, ws.Cells("A1:C1").Select(cell => cell.GetText()));
        for (var i = 0; i < 3; ++i)
        {
            var cell = otherSheet.Cell(i + 1, 1);
            Assert.AreEqual(($"COLUMN(T[{expected[i]}])", (XLCellValue)(i + 1)), (cell.FormulaA1, cell.Value));
        }
    }

    [Test]
    [Issue("230")]
    public void Shift_that_moves_the_table_keeps_its_fields_and_its_totals([Values] bool rows, [Values] bool isInsert)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var table = ws.Cell("C3").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2) }).CreateTable("T").SetShowTotalsRow();
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("B").TotalsRowFormulaA1 = "MAX(D4:D5)";
        ws.Cell("K1").FormulaA1 = "SUM(T[B])";
        wb.RecalculateAllFormulas();

        var cells = rows ? ws.Range("C1:D1") : ws.Range("A3:A6");
        switch (rows, isInsert)
        {
            case (true, true): cells.InsertRowsAbove(1); break;
            case (true, false): cells.Delete(XLShiftDeletedCells.ShiftCellsUp); break;
            case (false, true): cells.InsertColumnsBefore(1); break;
            case (false, false): cells.Delete(XLShiftDeletedCells.ShiftCellsLeft); break;
        }

        Assert.AreEqual((XLTotalsRowFunction.Sum, XLTotalsRowFunction.Custom), (table.Field("A").TotalsRowFunction, table.Field("B").TotalsRowFunction));
        Assert.AreEqual(((XLCellValue)4, (XLCellValue)2, (XLCellValue)3), (table.Field("A").TotalsCell!.Value, table.Field("B").TotalsCell!.Value, ws.Cell("K1").Value));
    }

    [Test]
    [Issue("230")]
    public void Resize_to_a_different_header_row_removes_the_functions_of_the_removed_fields([Values("A2:B5", "A2:B4", "A2:B7", "A2:C5", "A2:A5", "B2:B5")] string range)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotals(wb);

        table.Resize(range);
        CollectionAssert.DoesNotContain(table.Fields.Select(field => field.Name), "A");
        CollectionAssert.AreEqual(Enumerable.Repeat(XLTotalsRowFunction.None, table.Fields.Count()), table.Fields.Select(field => field.TotalsRowFunction));
        CollectionAssert.IsEmpty(table.Worksheet.CellsUsed(cell => cell.HasFormula));
    }

    [TestCase("A2:B5", "A5")]
    [TestCase("A2:B4", "A6")]
    [TestCase("A2:B7", "A7")]
    [TestCase("B2:B5", "A5")]
    [Issue("230")]
    public void Resize_to_a_different_header_row_keeps_the_totals_of_the_user(string range, string formulaCell)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        table.Field("A").TotalsRowFormulaA1 = "MAX(D1:D9)+1";
        table.Field("B").TotalsRowLabel = "label";

        table.Resize(range);
        var ws = table.Worksheet;
        Assert.AreEqual("MAX(D1:D9)+1", ws.CellsUsed(cell => cell.HasFormula).Single().FormulaA1);
        Assert.True(ws.Cell(formulaCell).HasFormula);
        if (range != "A2:B4")
            Assert.AreEqual("label", table.Fields.Last().TotalsRowLabel);

        foreach (var field in table.Fields)
            Assert.AreEqual(field.TotalsCell!.HasFormula ? XLTotalsRowFunction.Custom : XLTotalsRowFunction.None, field.TotalsRowFunction);
    }

    [TestCase("A2:B5", "B5", "SUBTOTAL(109,[A])")]
    [TestCase("A2:B5", "B5", "SUM([A])")]
    [TestCase("A2:B4", "B4", "SUBTOTAL(109,[A])")]
    [TestCase("A2:B4", "B4", "SUM([A])")]
    [TestCase("A2:B7", "B7", "SUBTOTAL(109,[A])")]
    [TestCase("A2:B7", "B7", "SUM([A])")]
    [TestCase("B2:B5", "B5", "SUBTOTAL(109,[A])")]
    [TestCase("B2:B5", "B5", "SUM(T[A])")]
    [Issue("230")]
    public void Resize_to_a_different_header_row_moves_the_total_with_its_field(string range, string totalsCell, string expectedFormula)
    {
        var hasFunction = expectedFormula.StartsWith("SUBTOTAL");
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        ws.Cell("A2").InsertData(new object[] { ("New", "A") });
        if (hasFunction)
            table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        else
            table.Field("A").TotalsRowFormulaA1 = "SUM([A])";

        table.Resize(range);
        var cell = ws.CellsUsed(cell => cell.HasFormula).Single();
        Assert.AreEqual((totalsCell, expectedFormula), (cell.Address.ToString(), cell.FormulaA1));
        Assert.AreEqual((XLCellValue)(range == "A2:B4" ? 2 : 5), cell.Value);
        Assert.AreEqual(hasFunction ? XLTotalsRowFunction.Sum : XLTotalsRowFunction.Custom, table.Field("A").TotalsRowFunction);
        CollectionAssert.AreEqual(Enumerable.Repeat(XLTotalsRowFunction.None, table.Fields.Count() - 1), table.Fields.SkipLast(1).Select(field => field.TotalsRowFunction));
    }

    [Test]
    [Issue("230")]
    public void Resize_to_a_header_row_with_a_different_case_keeps_all_totals([Values("A2:B4", "A2:B5", "A2:B7")] string range, [Values] bool hasLabel)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        ws.Cell("A2").InsertData(new object[] { ("b", "A") });
        var fields = table.Fields.ToList();
        if (hasLabel)
            fields[0].TotalsRowLabel = "Total";
        else
            fields[0].TotalsRowFunction = XLTotalsRowFunction.Sum;

        fields[1].TotalsRowFunction = XLTotalsRowFunction.Maximum;

        table.Resize(range);

        Assert.AreEqual(("A", "b"), (fields[0].Name, fields[1].Name));
        Assert.AreEqual("SUBTOTAL(104,[b])", fields[1].TotalsCell!.FormulaA1);
        Assert.AreEqual(XLTotalsRowFunction.Maximum, fields[1].TotalsRowFunction);
        Assert.AreEqual(hasLabel ? "" : "SUBTOTAL(109,[A])", fields[0].TotalsCell!.FormulaA1);
        Assert.AreEqual(hasLabel ? XLTotalsRowFunction.None : XLTotalsRowFunction.Sum, fields[0].TotalsRowFunction);
        Assert.AreEqual(hasLabel ? "Total" : null, fields[0].TotalsRowLabel);
        if (hasLabel)
            Assert.AreEqual("Total", fields[0].TotalsCell!.Value.GetText());
    }

    [TestCase("A", "New", "B", "SUM([A])", "SUM(T[A])", 1)]
    [TestCase("A", "New", "B", "SUM([@A],[#Data],[[A]:[A]])", "SUM(T[@A],T[#Data],T[[A]:[A]])", null)]
    [TestCase("A", "New", "B", "ROWS([#Data])+SUM(T[A])", "ROWS(T[#Data])+SUM(T[A])", 2)]
    [TestCase("New", "B", "A", "SUM([[A]:[B]])+MAX([B])", "SUM(#REF!)+MAX(T[B])", null)]
    [TestCase("3", "1", "A", "SUM([A])", "SUM(#REF!)", null)]
    [Issue("230")]
    public void Total_of_the_user_has_its_table_when_a_new_header_row_removes_its_field(string firstName, string secondName, string totalsColumn, string formula, string expectedFormula, double? expectedValue)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        ws.Cell("A2").InsertData(new object[] { (firstName, secondName) });
        table.Field(totalsColumn).TotalsRowFormulaA1 = formula;

        // The new totals row moves the old one below the table.
        table.Resize("A2:B4");

        var cell = ws.Cell(totalsColumn + "6");
        Assert.AreEqual(expectedFormula, cell.FormulaA1);
        Assert.AreEqual(expectedValue is { } value ? (XLCellValue)value : cell.Value, cell.Value);
        Assert.AreEqual(expectedValue is null, cell.Value.IsError);
    }

    [TestCase("B2:B2", true, "B6")]
    [TestCase("B4:B5", true, "B6")]
    [TestCase("B5:B5", false, "C5")]
    [Issue("230")]
    public void Total_of_the_user_has_its_table_when_an_insert_moves_only_its_cell_out_of_the_table(string range, bool insertRows, string totalsCell)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("A").TotalsRowFormulaA1 = "MAX([A])";
        table.Field("B").TotalsRowFormulaA1 = "SUM([A])";

        if (insertRows)
            ws.Range(range).InsertRowsAbove(1);
        else
            ws.Range(range).InsertColumnsBefore(1);

        Assert.AreEqual("A1:B5", table.RangeAddress.ToString());
        Assert.AreEqual(("SUM(T[A])", (XLCellValue)6), (ws.Cell(totalsCell).FormulaA1, ws.Cell(totalsCell).Value));
        Assert.AreEqual("MAX([A])", ws.Cell("A5").FormulaA1);
    }

    [TestCase(null, "SUM(T[A])")]
    [TestCase("F1:G2", "SUM([A])")]
    [TestCase("B1:B5", "SUM([A])")]
    [Issue("230")]
    public void Total_that_leaves_a_removed_table_has_the_name_only_if_no_other_table_has_the_reference(string otherRange, string expectedFormula)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("B").TotalsRowFormulaA1 = "SUM([A])";
        ws.Tables.Remove("T");

        // The first table has the name of the removed table. The second one has its cells.
        if (otherRange is not null)
            ws.Range(otherRange).CreateTable(otherRange == "F1:G2" ? "T" : "Other");

        table.Resize("A1:A5");
        Assert.AreEqual(expectedFormula, ws.Cell("B5").FormulaA1);

        if (otherRange is null)
        {
            ws.Tables.Add(table);
            Assert.AreEqual((XLCellValue)6, ws.Cell("B5").Value);
        }
    }

    [Test]
    [Issue("230")]
    public void Text_of_a_label_keeps_its_quote_when_the_totals_row_comes_back()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        table.Worksheet.Tables.Remove("T");
        table.Worksheet.Cell("A5").Value = "''total";

        table.SetShowTotalsRow(false).SetShowTotalsRow();
        Assert.AreEqual("'total", table.Worksheet.Cell("A5").GetText());
    }

    // The label of the longest text of a cell has a second quote, so it is longer than the text of a cell can be.
    [Test]
    [Issue("230")]
    public void Text_of_a_totals_cell_keeps_its_quote([Values(5, 32766)] int length, [Values("write", "hide", "more rows", "new header row")] string change)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        var text = "'" + new string('x', length);
        ((XLCell)ws.Cell("B5")).SetContent(text, setTableHeader: true, checkMergedRanges: true);
        switch (change)
        {
            case "hide":
                table.SetShowTotalsRow(false).SetShowTotalsRow();
                break;
            case "more rows":
                table.Resize("A1:B6");
                break;
            case "new header row":
                table.Resize("A2:B5");
                break;
        }

        Assert.AreEqual((text, "'" + text), (table.Field(1).TotalsCell!.GetText(), table.Field(1).TotalsRowLabel));
        Assert.DoesNotThrow(() => wb.SaveAs(new MemoryStream()));
    }

    [Test]
    [Issue("230")]
    public void Label_of_a_removed_field_keeps_its_quote([Values(5, 32766)] int length)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var text = "'" + new string('x', length);
        ((XLCell)table.Worksheet.Cell("B5")).SetContent(text, setTableHeader: true, checkMergedRanges: true);

        table.Resize("A1:A6");
        Assert.AreEqual(text, table.Worksheet.Cell("B6").GetText());
    }

    /// <summary>
    /// The object has a generated name, but no formula can use it. A later table can get the same name.
    /// </summary>
    [Test]
    [Issue("230")]
    public void Total_of_a_range_as_a_table_does_not_get_the_name_of_the_object([Values] bool isResized)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var table = ws.Cell("A1").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2), (2, 3) }).AsTable();
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFormulaA1 = "MAX([B])";

        if (isResized)
            table.Resize("A1:A5");
        else
            ws.Range("B2").InsertRowsAbove(1);

        CollectionAssert.DoesNotContain(ws.CellsUsed(c => c.HasFormula).Select(c => c.FormulaA1.Contains(table.Name)), true);
        GC.KeepAlive(table);
    }

    /// <summary>
    /// Create the table A1:B5 with a sum in each totals cell.
    /// </summary>
    private static IXLTable CreateTableWithTotals(XLWorkbook wb)
    {
        var table = CreateTable(wb).SetShowTotalsRow();
        foreach (var field in table.Fields)
            field.TotalsRowFunction = XLTotalsRowFunction.Sum;

        return table;
    }

    private static IXLTable CreateTable(XLWorkbook wb)
    {
        return wb.AddWorksheet("S").Cell("A1").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2), (2, 3) }).CreateTable("T");
    }
}
