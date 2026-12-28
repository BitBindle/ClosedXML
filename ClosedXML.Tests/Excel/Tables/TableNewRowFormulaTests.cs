#nullable enable

using System;
using System.Collections;
using System.Data;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// The new rows of <c>AppendData</c> and <c>ReplaceData</c> in the columns without data.
/// </summary>
[TestFixture]
[Issue("291")]
public class TableNewRowFormulaTests
{
    private const string Formula = "T[[#This Row],[A]]*2";

    [Test]
    public void New_row_gets_the_formula_of_the_column_but_no_constant(
        [Values("generic", "untyped", "transposed", "data table")] string source, [Values] bool append, [Values] bool hasTotalsRow)
    {
        using var wb = CreateTable(out var table);
        table.ShowTotalsRow = hasTotalsRow;
        var ws = table.Worksheet;

        // Both changes give the new data rows 4 and 5.
        WriteData(table, source, append, propagateExtraColumns: false);

        Assert.AreEqual(hasTotalsRow ? "A1:D6" : "A1:D5", table.RangeAddress.ToString());
        AssertRow(ws, 2, "x", Formula, "ROW()");
        AssertRow(ws, 3, "y", Formula, "ROW()+1");
        AssertRow(ws, 4, "", Formula, "");
        AssertRow(ws, 5, "", Formula, "");
        Assert.AreEqual(ws.Cell("A5").GetDouble() * 2, ws.Cell("C5").Value);
    }

    // The expected cells are a recorded result of Excel 16 for Windows. The new rows came from typed text, from the Tab key and
    // from a paste below the table.
    [Test]
    public void New_rows_have_the_cells_that_Excel_gives([Values(1, 2)] int count, [Values] bool hasTotalsRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A5").InsertData(new[]
        {
            new object[] { "Name", "Constant", "Formula", "Mixed" },
            ["one", 1],
            ["two", 1],
            ["three", 1]
        });
        var table = ws.Range("A5:D8").CreateTable("T");
        foreach (var cell in ws.Range("C6:C8").Cells())
            cell.FormulaA1 = "T[[#This Row],[Name]]&\"!\"";

        ws.Cell("D6").FormulaA1 = "ROW()";
        ws.Cell("D7").Value = "text";
        ws.Cell("D8").FormulaA1 = "ROW()";
        table.ShowTotalsRow = hasTotalsRow;

        table.AppendData(new[] { "new 1", "new 2" }.Take(count));

        Assert.AreEqual(8 + count, table.DataRange!.LastRow().RowNumber());
        foreach (var row in ws.Rows(9, 8 + count))
        {
            var name = $"new {row.RowNumber() - 8}";
            Assert.AreEqual(name, row.Cell(1).Value);
            Assert.IsTrue(row.Cell(2).IsEmpty(XLCellsUsedOptions.Contents));
            Assert.AreEqual("T[[#This Row],[Name]]&\"!\"", row.Cell(3).FormulaA1);
            Assert.AreEqual(name + "!", row.Cell(3).Value);
            Assert.IsTrue(row.Cell(4).IsEmpty(XLCellsUsedOptions.Contents));
        }
    }

    [Test]
    public void New_row_gets_the_values_and_the_formulas_of_the_last_row_if_the_parameter_is_true(
        [Values("generic", "untyped", "transposed", "data table")] string source, [Values] bool append)
    {
        using var wb = CreateTable(out var table);

        WriteData(table, source, append, propagateExtraColumns: true);

        Assert.AreEqual("A1:D5", table.RangeAddress.ToString());
        AssertRow(table.Worksheet, 4, "y", Formula, "ROW()+1");
        AssertRow(table.Worksheet, 5, "y", Formula, "ROW()+1");
    }

    [Test]
    public void Replace_without_new_rows_changes_no_other_column([Values(1, 2)] int count)
    {
        using var wb = CreateTable(out var table);

        table.ReplaceData(Enumerable.Range(7, count));

        Assert.AreEqual(count, table.DataRange!.RowCount());
        AssertRow(table.Worksheet, 2, "x", Formula, "ROW()");
        if (count == 2)
            AssertRow(table.Worksheet, 3, "y", Formula, "ROW()+1");
    }

    [Test]
    public void Reference_of_the_formula_moves_with_the_row_and_with_the_cells_below_the_table()
    {
        using var wb = CreateTable(out var table);
        var ws = table.Worksheet;
        ws.Cell("C10").Value = 100;
        ws.Cell("C2").FormulaA1 = "A2+$C$10";
        ws.Cell("C3").FormulaA1 = "A3+$C$10";

        table.AppendData(new[] { 7, 8 });

        Assert.AreEqual("A2+$C$12", ws.Cell("C2").FormulaA1);
        Assert.AreEqual("A5+$C$12", ws.Cell("C5").FormulaA1);
        Assert.AreEqual(108, ws.Cell("C5").Value);
    }

    [Test]
    public void Record_with_more_values_than_the_others_keeps_its_values()
    {
        using var wb = CreateTable(out var table);

        table.AppendData(new[] { new object[] { 7 }, new object[] { 8, "b", "c" } });

        AssertRow(table.Worksheet, 4, "", "", "");
        AssertRow(table.Worksheet, 5, "b", "", "");
        Assert.AreEqual("c", table.Worksheet.Cell("C5").Value);
    }

    [Test]
    public void New_row_gets_the_type_of_an_array_formula([Values] bool isDynamic, [Values] bool isLoaded)
    {
        using var wb = CreateTableWithArrayFormulas(isDynamic, out var table);
        using var loaded = SaveAndLoad(wb);
        table = isLoaded ? loaded.Table("T") : table;
        table.AppendData(new[] { 7, 8 });

        var cell = table.Worksheet.Cell("C5");
        Assert.AreEqual(isDynamic, cell.HasDynamicFormula);
        Assert.AreEqual(!isDynamic, cell.HasArrayFormula);
        Assert.AreEqual("SUM(A$2:A5*1)", cell.FormulaA1);
        Assert.AreEqual(18, cell.Value);
    }

    [Test]
    public void Column_with_a_different_first_cell_gives_the_type_of_its_first_array_formula([Values] bool isDynamic, [Values] bool isFormula)
    {
        using var source = CreateTableWithArrayFormulas(isDynamic, out _);
        using var wb = SaveAndLoad(source);
        var ws = wb.Worksheet(1);
        ws.Cell("C2").Clear(XLClearOptions.Contents);
        if (isFormula)
            ws.Cell("C2").FormulaA1 = "1+1";
        else
            ws.Cell("C2").Value = 0;

        ws.Table("T").AppendData(new[] { 7 });

        var cell = ws.Cell("C4");
        Assert.AreEqual((isDynamic, !isDynamic, "SUM(A$2:A4*1)"), (cell.HasDynamicFormula, cell.HasArrayFormula, cell.FormulaA1));
    }

    [Test]
    public void Formula_of_the_file_applies_if_a_cell_of_the_column_has_a_constant([Values] bool append)
    {
        using var file = SaveWithConstant();
        using var wb = new XLWorkbook(file);
        var table = wb.Table("T");

        WriteData(table, "generic", append, propagateExtraColumns: false);

        Assert.AreEqual(0, table.Worksheet.Cell("C3").Value);
        AssertRow(table.Worksheet, 4, "", Formula, "");
        AssertRow(table.Worksheet, 5, "", Formula, "");
    }

    [Test]
    public void Formula_of_the_cells_does_not_stay_in_the_table_after_the_change()
    {
        using var wb = CreateTable(out var table);
        table.AppendData(new[] { 7 });

        // Without a formula of the file, a column with a constant in a cell has no calculated column formula.
        table.Worksheet.Cell("C3").Value = 0;
        table.AppendData(new[] { 8 });

        AssertRow(table.Worksheet, 4, "", Formula, "");
        AssertRow(table.Worksheet, 5, "", "", "");
    }

    [Test]
    public void Formula_of_the_cells_does_not_stay_in_the_table_after_a_change_that_throws([Values] bool append)
    {
        using var wb = CreateTable(out var table);
        var ws = table.Worksheet;
        ws.Range("A10:F10").FormulaArrayA1 = "1";

        // The insert would move only some cells of the array formula.
        Assert.Throws<InvalidOperationException>(() => WriteData(table, "generic", append, propagateExtraColumns: false));

        Assert.IsTrue(((XLTable)table).Fields.Cast<XLTableField>().All(field => field.CalculatedColumnFormula is null));
        ws.Range("A10:F10").Clear();
        ws.Cell("C3").Value = 0;
        table.AppendData(new[] { 7 });
        Assert.IsTrue(ws.Cell("C4").IsEmpty(XLCellsUsedOptions.Contents));
    }

    [Test]
    public void New_row_has_no_formula_that_the_parser_can_not_read([Values] bool append)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new object[] { "A", "B" }, [1] });
        ws.Cell("B2").FormulaA1 = "SUM(A2";
        var table = ws.Range("A1:B2").CreateTable("T");

        if (append)
            table.AppendData(new[] { 2 });
        else
            table.ReplaceData(new[] { 1, 2 });

        Assert.AreEqual("SUM(A2", ws.Cell("B2").FormulaA1);
        Assert.IsTrue(ws.Cell("B3").IsEmpty(XLCellsUsedOptions.Contents));
    }

    [Test]
    public void Loaded_table_without_data_rows_gets_the_formula_of_the_file([Values] bool append)
    {
        using var source = CreateTable(out _);
        using var wb = LoadWithoutDataRows(source);
        var table = wb.Table("T");
        Assert.IsNull(table.DataRange);

        WriteData(table, "generic", append, propagateExtraColumns: false);

        // The append first adds a blank data row.
        Assert.AreEqual(append ? "A1:D4" : "A1:D5", table.RangeAddress.ToString());
        AssertRow(table.Worksheet, 2, "", append ? "" : Formula, "");
        for (var row = 3; row <= table.RangeAddress.LastAddress.RowNumber; ++row)
            AssertRow(table.Worksheet, row, "", Formula, "");
    }

    /// <summary>
    /// The file does not have the type, because no cell has the formula.
    /// </summary>
    [Test]
    public void Loaded_table_without_data_rows_gets_array_formulas_that_do_not_spill([Values] bool isDynamic)
    {
        using var source = CreateTableWithArrayFormulas(isDynamic, out _);
        using var wb = LoadWithoutDataRows(source);

        wb.Table("T").ReplaceData(new[] { 7, 8 });

        CollectionAssert.AreEqual(new[] { true, true }, wb.Worksheet(1).Cells("C2:C3").Select(cell => cell.HasArrayFormula));
    }

    private static XLWorkbook LoadWithoutDataRows(XLWorkbook source)
    {
        using var file = PackageEditor.Save(source);
        using var fileWithoutData = PackageEditor.Edit(file, "xl/tables/table1.xml", text => text.Replace("A1:D3", "A1:D1"));
        var wb = new XLWorkbook(fileWithoutData);
        wb.Worksheet(1).Range("A2:D3").Clear();
        return wb;
    }

    private static XLWorkbook CreateTable(out IXLTable table)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new object[] { "A", "B", "C", "D" }, [1, "x"], [2, "y"] });
        table = ws.Range("A1:D3").CreateTable("T");
        ws.Range("C2:C3").FormulaA1 = Formula;
        ws.Cell("D2").FormulaA1 = "ROW()";
        ws.Cell("D3").FormulaA1 = "ROW()+1";
        return wb;
    }

    private static MemoryStream SaveWithConstant()
    {
        using var wb = CreateTable(out _);
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        loaded.Worksheet(1).Cell("C3").Value = 0;
        return PackageEditor.Save(loaded);
    }

    private static void WriteData(IXLTable table, string source, bool append, bool propagateExtraColumns)
    {
        var numbers = append ? new[] { 7, 8 } : [5, 6, 7, 8];
        switch (source)
        {
            case "generic":
                _ = append ? table.AppendData(numbers, propagateExtraColumns) : table.ReplaceData(numbers, propagateExtraColumns);
                break;
            case "untyped":
                IEnumerable untyped = numbers;
                _ = append ? table.AppendData(untyped, propagateExtraColumns) : table.ReplaceData(untyped, propagateExtraColumns);
                break;
            case "transposed":
                var column = new[] { numbers };
                _ = append ? table.AppendData(column, transpose: true, propagateExtraColumns) : table.ReplaceData(column, transpose: true, propagateExtraColumns);
                break;
            case "data table":
                using (var data = new DataTable())
                {
                    data.Columns.Add("A", typeof(int));
                    foreach (var number in numbers)
                        data.Rows.Add(number);

                    _ = append ? table.AppendData(data, propagateExtraColumns) : table.ReplaceData(data, propagateExtraColumns);
                }

                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(source));
        }
    }

    /// <param name="ws">The sheet.</param>
    /// <param name="row">The row.</param>
    /// <param name="b">The value of column B.</param>
    /// <param name="c">The formula of column C.</param>
    /// <param name="d">The formula of column D. Without a formula, the cell must be empty.</param>
    private static void AssertRow(IXLWorksheet ws, int row, string b, string c, string d)
    {
        Assert.AreEqual(b, ws.Cell(row, 2).GetString(), $"B{row}");
        Assert.AreEqual(c, ws.Cell(row, 3).FormulaA1, $"C{row}");
        Assert.AreEqual(d, ws.Cell(row, 4).FormulaA1, $"D{row}");
        Assert.AreEqual(d.Length == 0, ws.Cell(row, 4).IsEmpty(), $"D{row}");
    }

    private static XLWorkbook CreateTableWithArrayFormulas(bool isDynamic, out IXLTable table)
    {
        var wb = CreateTable(out table);
        for (var row = 2; row <= 3; ++row)
        {
            var formula = $"SUM(A$2:A{row}*1)";
            if (isDynamic)
                table.Worksheet.Cell(row, 3).SetDynamicFormulaA1(formula);
            else
                table.Worksheet.Range(row, 3, row, 3).FormulaArrayA1 = formula;
        }

        return wb;
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        using var file = new MemoryStream();
        wb.SaveAs(file, validate: true);
        return new XLWorkbook(file);
    }
}
