using System;
using System.Data;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// A change of the cells must not put two tables on the same cells. ClosedXML can't load a file with such tables. It must also
/// not move only some cells of a table. Excel refuses such a change with the message "The operation is attempting to shift cells
/// in a table on your worksheet".
/// </summary>
[TestFixture]
public class TableOverlapTests
{
    private static readonly (string Name, Action<IXLTable> Change)[] GrowingRows =
    [
        ("Totals row", table => table.ShowTotalsRow = true),
        ("Rows below the table", table => table.InsertRowsBelow(1)),
        ("Rows above the table", table => table.InsertRowsAbove(1, true)),
        ("Rows below the data", table => table.DataRange!.InsertRowsBelow(1)),
        ("Rows below the last row", table => table.DataRange!.LastRow().InsertRowsBelow(1)),
        ("Rows above the first data row", table => table.DataRange!.FirstRow().InsertRowsAbove(1)),
        ("Rows above the cells", table => table.Worksheet.Range("B3").InsertRowsAbove(1)),
        ("Move of the table", table => table.Worksheet.Range("B1").InsertRowsAbove(1)),
        ("Append", table => table.AppendData(new[] { 1 })),
        ("Append of a transposed record", table => table.AppendData(new[] { new[] { 1 } }, transpose: true)),
        ("Replace", table => table.ReplaceData(new[] { 1, 2, 3 }))
    ];

    private static readonly TestCaseData[] OverlappingRows = (
        from change in GrowingRows
        from other in new[] { "A5:B6", "B5:C6", "A5:D7" }
        select new TestCaseData(change.Change, other).SetArgDisplayNames(change.Name, other)).ToArray();

    // The table is not on the new row, but the change would move only some of its columns.
    private static readonly TestCaseData[] RowsAboveWiderTable = GrowingRows
        .Select(change => new TestCaseData(change.Change, "A7:B8").SetArgDisplayNames(change.Name, "A7:B8")).ToArray();

    [TestCaseSource(nameof(OverlappingRows))]
    [TestCaseSource(nameof(RowsAboveWiderTable))]
    [Issue("354")]
    [Issue("251")]
    public void Change_does_not_put_a_table_on_a_table_below(Action<IXLTable> change, string otherAddress)
    {
        using var wb = CreateWorkbook("B2:B4", otherAddress);

        AssertThrowsWithoutChange(wb, () => change(wb.Table("T")));
    }

    private static readonly TestCaseData[] RowsWithSpace = (
        from change in GrowingRows
        from other in new[] { "B5:B6", "C2:D5" }
        select new TestCaseData(change.Change, other).SetArgDisplayNames(change.Name, other)).ToArray();

    [TestCaseSource(nameof(RowsWithSpace))]
    [Issue("354")]
    public void Table_grows_if_the_other_table_moves_or_is_not_in_the_way(Action<IXLTable> change, string otherAddress)
    {
        using var wb = CreateWorkbook("B2:B4", otherAddress);

        change(wb.Table("T"));

        AssertCanLoad(wb);
    }

    private static readonly TestCaseData[] ColumnChanges = new (string Name, Action<IXLTable> Change)[]
    {
        ("Columns after the table", table => table.InsertColumnsAfter(1)),
        ("Columns before the table", table => table.InsertColumnsBefore(1, true)),
        ("Columns before the cells", table => table.Worksheet.Range("B2:B3").InsertColumnsBefore(1)),
        ("Move of the table", table => table.Worksheet.Range("A2:A3").InsertColumnsBefore(1))
    }.Select(x => new TestCaseData(x.Change).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(ColumnChanges))]
    [Issue("354")]
    public void Change_does_not_put_a_table_on_a_table_to_the_right(Action<IXLTable> change)
    {
        using var wb = CreateWorkbook("A2:B3", "C1:D3");

        AssertThrowsWithoutChange(wb, () => change(wb.Table("T")));
    }

    private static readonly TestCaseData[] Deletes = new (string Name, Action<IXLWorksheet> Delete)[]
    {
        ("Cell", ws => ws.Cell("B1").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("Range", ws => ws.Range("B1:B2").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("Rows of a range", ws => ws.Range("B1:B2").Rows().Delete()),
        ("Row of the upper table", ws => ws.Table("Upper").DataRange!.LastRow().Delete()),
        ("Rows of the upper table", ws => ws.Table("Upper").DataRange!.Rows().Delete()),
        ("Fewer records", ws => ws.Table("Upper").ReplaceData(new[] { 1 })),
        ("Totals row", ws => ws.Table("Upper").ShowTotalsRow = false)
    }.Select(x => new TestCaseData(x.Delete).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(Deletes))]
    [Issue("354")]
    public void Delete_does_not_move_a_table_to_a_table_above(Action<IXLWorksheet> delete)
    {
        using var wb = CreateWorkbook("B9:B10", "A7:B8", ws => ws.Range("B3:B5").CreateTable("Upper").ShowTotalsRow = true);

        AssertThrowsWithoutChange(wb, () => delete(wb.Worksheet(1)));
    }

    [Test]
    [Issue("354")]
    public void Delete_of_columns_does_not_move_a_table_to_a_table_on_the_left([Values] bool hasParts)
    {
        using var wb = CreateWorkbook("E2:F3", "C1:D3");
        var range = wb.Worksheet(1).Range("A2:B3");

        AssertThrowsWithoutChange(wb, () =>
        {
            if (hasParts)
                range.Columns().Delete();
            else
                range.Delete(XLShiftDeletedCells.ShiftCellsLeft);
        });
    }

    /// <summary>
    /// A delete of some columns of a table does not make the table smaller.
    /// </summary>
    [Test]
    [Issue("354")]
    public void Delete_does_not_move_a_table_to_the_deleted_columns_of_a_table([Values] bool hasParts)
    {
        using var wb = CreateWorkbook("F9:F10", "E7:F8");
        var range = wb.Worksheet(1).Range("F6:F8");

        AssertThrowsWithoutChange(wb, () =>
        {
            if (hasParts)
                range.Rows().Delete();
            else
                range.Delete(XLShiftDeletedCells.ShiftCellsUp);
        });
    }

    /// <summary>
    /// The check uses the places after the last part.
    /// </summary>
    [Test]
    [Issue("354")]
    public void Delete_of_many_parts_can_remove_the_table_in_the_way()
    {
        using var wb = CreateWorkbook("B9:B10", "A6:B8");
        var ws = wb.Worksheet(1);

        ws.Range("A4:B8").Rows().Delete();

        Assert.AreEqual("B4:B5", wb.Table("T").RangeAddress.ToString());
        AssertCanLoad(wb);
    }

    // An insert that is larger than the table would move the table below the other table.
    [TestCase(1, false)]
    [TestCase(1, true)]
    [TestCase(5, false)]
    [TestCase(5, true)]
    [Issue("354")]
    public void Insert_above_the_first_row_of_a_table_without_header_row_does_not_put_it_on_a_table_below(int rows, bool isRow)
    {
        using var wb = CreateWorkbook("B1:B3", "D1:E2");
        var table = wb.Table("T");
        table.ShowTotalsRow = true;
        table.ShowHeaderRow = false;
        wb.Worksheet(1).Range("A6:B7").CreateTable("Below");

        AssertThrowsWithoutChange(wb, () =>
        {
            if (isRow)
                table.DataRange.FirstRow().InsertRowsAbove(rows);
            else
                table.DataRange.InsertRowsAbove(rows);
        });
    }

    private static readonly TestCaseData[] ShiftsOfPart = new (string Name, Action<IXLWorksheet> Shift)[]
    {
        ("Insert above some header cells", ws => ws.Range("B2:C2").InsertRowsAbove(1)),
        ("Insert above some columns", ws => ws.Range("D1:F1").InsertRowsAbove(1)),
        ("Insert in one column", ws => ws.Cell("C3").InsertCellsAbove(1)),
        ("Insert before some rows", ws => ws.Range("A2:A3").InsertColumnsBefore(1)),
        ("Insert in one row", ws => ws.Cell("C3").InsertCellsBefore(1)),
        ("Delete of cells above some columns", ws => ws.Range("A1:B1").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("Delete of one cell with a shift up", ws => ws.Cell("D4").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("Delete of one cell with a shift to the left", ws => ws.Cell("D4").Delete(XLShiftDeletedCells.ShiftCellsLeft)),
        ("Delete of cells before some rows", ws => ws.Range("A3:A9").Delete(XLShiftDeletedCells.ShiftCellsLeft)),
        ("Delete of many cells", ws => ws.Range("B3:C4").Rows().Delete()),
        ("Transpose", ws => ws.Range("B2:C4").Transpose(XLTransposeOptions.MoveCells))
    }.Select(x => new TestCaseData(x.Shift).SetArgDisplayNames(x.Name)).ToArray();

    // The table has the cells B2:D4 and is the only table of the sheet.
    [TestCaseSource(nameof(ShiftsOfPart))]
    [Issue("251")]
    public void Shift_of_a_part_of_a_table_throws_before_the_first_change(Action<IXLWorksheet> shift)
    {
        using var wb = CreateWorkbook("B2:D4", "F20:F21");
        var ws = wb.Worksheet(1);
        ws.Tables.Remove("Other");

        AssertThrowsWithoutChange(wb, () => shift(ws));
    }

    private static readonly TestCaseData[] ShiftsOfTable = new (string Name, Action<IXLWorksheet> Shift, string Address)[]
    {
        ("Insert above all columns", ws => ws.Range("B1:D1").InsertRowsAbove(1), "B3:D5"),
        ("Insert of a data row", ws => ws.Range("B4:D4").InsertRowsAbove(1), "B2:D5"),
        ("Insert below", ws => ws.Range("C5").InsertRowsAbove(1), "B2:D4"),
        ("Insert after", ws => ws.Range("E3").InsertColumnsBefore(1), "B2:D4"),
        ("Insert before all rows", ws => ws.Range("A2:A4").InsertColumnsBefore(1), "C2:E4"),
        ("Delete of a data row", ws => ws.Range("A3:D3").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:D3"),
        ("Delete of a column", ws => ws.Range("C1:C4").Delete(XLShiftDeletedCells.ShiftCellsLeft), "B2:C4"),
        ("Delete below", ws => ws.Range("C5").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:D4")
    }.Select(x => new TestCaseData(x.Shift, x.Address).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(ShiftsOfTable))]
    [Issue("251")]
    public void Shift_that_moves_no_cell_or_all_cells_of_a_line_of_the_table_is_possible(Action<IXLWorksheet> shift, string expectedAddress)
    {
        using var wb = CreateWorkbook("B2:D4", "F20:F21");

        shift(wb.Worksheet(1));

        Assert.AreEqual(expectedAddress, wb.Table("T").RangeAddress.ToString());
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("354")]
    public void Removed_table_cannot_come_back_to_the_cells_of_a_new_table()
    {
        using var wb = CreateWorkbook("A1:B3", "D1:E3");
        var ws = wb.Worksheet(1);
        var table = wb.Table("T");
        ws.Tables.Remove("T");
        ws.Range("B3:C5").CreateTable("New");

        Assert.Throws<InvalidOperationException>(() => ws.Tables.Add(table));
        Assert.AreEqual("New,Other", string.Join(',', ws.Tables.Select(t => t.Name).Order()));

        ws.Tables.Remove("New");
        ws.Tables.Add(table);
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("364")]
    public void Removed_table_cannot_come_back_to_the_cells_of_a_filter()
    {
        using var wb = CreateWorkbook("A1:B3", "D1:E3");
        var ws = wb.Worksheet(1);
        var table = wb.Table("T");
        ws.Tables.Remove("T");
        ws.Range("A1:B3").SetAutoFilter();

        Assert.Throws<InvalidOperationException>(() => ws.Tables.Add(table));

        ws.AutoFilter.Clear();
        ws.Tables.Add(table);
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("354")]
    public void Header_row_does_not_put_a_table_on_a_table_below()
    {
        using var wb = CreateWorkbook("B2:B4", "D1:E3");
        var ws = wb.Worksheet(1);
        var table = wb.Table("T");
        table.ShowHeaderRow = false;
        ws.Cell("B2").Value = "Not empty";
        ws.Range("A5:B7").CreateTable("Below");

        AssertThrowsWithoutChange(wb, () => table.ShowHeaderRow = true);
    }

    [TestCaseSource(nameof(OverlappingRows))]
    [Issue("364")]
    public void Change_does_not_put_a_table_on_a_filter_below(Action<IXLTable> change, string filterAddress)
    {
        using var wb = CreateWorkbook("B2:B4", filterAddress);
        var ws = wb.Worksheet(1);
        ws.Tables.Remove("Other");
        ws.Range(filterAddress).SetAutoFilter();

        AssertThrowsWithoutChange(wb, () => change(wb.Table("T")));
    }

    [Test]
    [Issue("364")]
    public void Delete_does_not_move_the_filter_to_a_table()
    {
        using var wb = CreateWorkbook("A1:C4", "E1:F3");
        var ws = wb.Worksheet(1);
        ws.Range("A7:B9").SetAutoFilter();

        AssertThrowsWithoutChange(wb, () => ws.Range("A4:B6").Delete(XLShiftDeletedCells.ShiftCellsUp));
        ws.Range("A5:B6").Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual("A5:B7", ws.AutoFilter.Range.RangeAddress.ToString());
        AssertCanLoad(wb);
    }

    // The delete of many parts has one check. The sheet has only one table.
    [TestCase(true)]
    [TestCase(false)]
    [Issue("364")]
    public void Delete_of_many_parts_does_not_move_the_filter_to_a_table(bool isRows)
    {
        using var wb = CreateWorkbook(isRows ? "A1:C4" : "A1:B4", "E11:F12");
        var ws = wb.Worksheet(1);
        ws.Tables.Remove("Other");
        ws.Range(isRows ? "A7:B9" : "D1:E3").SetAutoFilter();

        AssertThrowsWithoutChange(wb, () =>
        {
            if (isRows)
                ws.Range("A4:B6").Rows().Delete();
            else
                ws.Range("B1:C3").Columns().Delete();
        });
    }

    [Test]
    [Issue("364")]
    public void Header_row_does_not_use_a_blank_row_of_the_filter()
    {
        using var wb = CreateWorkbook("B5:B7", "E1:F3");
        var ws = wb.Worksheet(1);
        ws.Cell("A5").Clear();
        ws.Cell("C5").Clear();
        var table = wb.Table("T");
        table.ShowHeaderRow = false;
        ws.Range("A2:C5").SetAutoFilter();

        table.ShowHeaderRow = true;

        Assert.AreEqual(("B6:B8", "A2:C5"), (table.RangeAddress.ToString(), ws.AutoFilter.Range.RangeAddress.ToString()));
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("364")]
    public void Disabled_filter_cannot_come_back_to_the_cells_of_a_new_table()
    {
        using var wb = CreateWorkbook("A1:B3", "E1:F3");
        var ws = wb.Worksheet(1);
        ws.Range("A5:B8").SetAutoFilter();
        ws.AutoFilter.Clear();
        ws.Range("B8:C10").CreateTable("New");

        Assert.Throws<InvalidOperationException>(() => ws.AutoFilter.IsEnabled = true);
        Assert.IsFalse(ws.AutoFilter.IsEnabled);

        ws.Tables.Remove("New");
        ws.AutoFilter.IsEnabled = true;
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("364")]
    public void Condition_stays_if_the_filter_cannot_come_back([Values] bool reapply)
    {
        using var wb = CreateWorkbook("A1:B3", "E1:F3");
        var ws = wb.Worksheet(1);
        ws.Range("A5:B8").SetAutoFilter().Column(1).EqualTo("A6");
        ws.AutoFilter.IsEnabled = false;
        ws.Range("B8:C10").CreateTable("New");

        Assert.Throws<InvalidOperationException>(() => ws.AutoFilter.Column(1).EqualTo("A7", reapply));
        Assert.Throws<InvalidOperationException>(() => ws.AutoFilter.Column(1).AddFilter("A7", reapply));

        ws.Tables.Remove("New");
        ws.AutoFilter.IsEnabled = true;
        ws.AutoFilter.Reapply();
        Assert.AreEqual(XLFilterType.Custom, ws.AutoFilter.Column(1).FilterType);
        Assert.AreEqual("A5,A6", string.Join(',', ws.AutoFilter.VisibleRows.Select(row => row.Cell(1).GetText())));
    }

    // The rows of the sheet move the table and the filter. The totals row moves the filter if the table has all its columns.
    [Test]
    [Issue("364")]
    public void Table_grows_if_the_filter_moves()
    {
        using var wb = CreateWorkbook("A2:C4", "E1:F3");
        var ws = wb.Worksheet(1);
        ws.Range("A5:B7").SetAutoFilter();

        ws.Row(1).InsertRowsAbove(1);
        wb.Table("T").ShowTotalsRow = true;

        Assert.AreEqual(("A3:C6", "A7:B9"), (wb.Table("T").RangeAddress.ToString(), ws.AutoFilter.Range.RangeAddress.ToString()));
        AssertCanLoad(wb);
    }

    // The insert would move only some cells of the listed table.
    [Test]
    [Issue("354")]
    public void Table_that_is_not_in_the_sheet_has_the_same_check()
    {
        using var wb = CreateWorkbook("D2:D4", "A5:B6");
        var table = wb.Worksheet(1).Range("B2:B4").AsTable("New");

        AssertThrowsWithoutChange(wb, () => table.ShowTotalsRow = true);
    }

    // The second row is equal to the first one, so only one delete moves the table up.
    [Test]
    [Issue("354")]
    public void Delete_of_equal_rows_of_a_range_has_the_check_of_one_delete()
    {
        using var wb = CreateWorkbook("A7:B9", "A1:C4");
        var ws = wb.Worksheet(1);

        ws.Range("A5:B6").Rows("1,1").Delete();

        Assert.AreEqual("A6:B8", wb.Table("T").RangeAddress.ToString());
        AssertCanLoad(wb);
        AssertThrowsWithoutChange(wb, () => ws.Range("A4:B5").Rows("1,1,2").Delete());
    }

    [Test]
    [Issue("354")]
    public void New_table_with_one_row_does_not_get_a_row_of_a_different_table()
    {
        using var wb = CreateWorkbook("D2:D4", "A6:B7");
        var ws = wb.Worksheet(1);

        AssertThrowsWithoutChange(wb, () => ws.Range("B5").CreateTable("New"));
    }

    [Test]
    [Issue("354")]
    public void Header_row_does_not_use_a_blank_row_of_the_table_above()
    {
        using var wb = CreateWorkbook("B5:B7", "A2:C3");
        var ws = wb.Worksheet(1);
        ws.Range("A4:C4").Clear();
        var other = wb.Table("Other");
        other.Resize("A2:C4");
        var table = wb.Table("T");
        table.ShowHeaderRow = false;
        other.Resize("A2:C5");

        table.ShowHeaderRow = true;

        Assert.AreEqual(("B6:B8", "A2:C5"), (table.RangeAddress.ToString(), other.RangeAddress.ToString()));
        Assert.AreEqual("B5", ws.Cell("B6").Value);
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("354")]
    public void Loaded_table_without_data_does_not_get_a_row_of_a_different_table()
    {
        using var wb = CreateWorkbook("B2:B3", "A4:B5");
        using var file = PackageEditor.Edit(PackageEditor.Save(wb), "xl/tables/table1.xml", xml => xml.Replace("B2:B3", "B2:B2"));
        using var loaded = new XLWorkbook(file);

        // The table gets a data row and the totals row.
        AssertThrowsWithoutChange(loaded, () => loaded.Table("T").ShowTotalsRow = true);
    }

    [Test]
    [Issue("354")]
    public void Insert_of_sheet_rows_moves_all_tables()
    {
        using var wb = CreateWorkbook("B2:B4", "A5:B6");

        wb.Worksheet(1).Row(4).InsertRowsAbove(2);

        Assert.AreEqual(("B2:B6", "A7:B8"), (wb.Table("T").RangeAddress.ToString(), wb.Table("Other").RangeAddress.ToString()));
        AssertCanLoad(wb);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("354")]
    public void Insert_at_a_row_with_the_old_columns_of_the_table_does_not_put_a_table_on_a_table_below(bool isBelow)
    {
        using var wb = CreateWorkbook("A1:A4", "B5:C6");
        var table = wb.Table("T");
        var row = table.DataRange.Row(isBelow ? 1 : 2);
        table.Resize("A1:B4");

        AssertThrowsWithoutChange(wb, () => _ = isBelow ? row.InsertRowsBelow(1) : row.InsertRowsAbove(1));
    }

    [Test]
    [Issue("354")]
    public void Delete_of_table_rows_deletes_an_equal_row_one_time()
    {
        using var wb = CreateWorkbook("B1:B6", "D8:E9");
        var ws = wb.Worksheet(1);
        ws.Range("B11:B12").CreateTable("Below");

        wb.Table("T").DataRange.Rows("2,2").Delete();

        Assert.AreEqual("T=B1:B5/False,Other=D8:E9/False,Below=B10:B11/False", GetTables());
        Assert.AreEqual("B2,B4,B5,B6", string.Join(',', ws.Cells("B2:B5").Select(cell => cell.Value)));
        AssertCanLoad(wb);

        string GetTables() => string.Join(',', ws.Tables.Select(table => $"{table.Name}={table.RangeAddress}/{table.ShowTotalsRow}"));
    }

    // The table Other has blank cells in its first column. The insert has a formula and a value in its cells.
    [TestCase("A5:B7", "B5", 1, 0, true)]
    [TestCase("A5:B7", "B5", 1, 0, false)]
    [TestCase("B7:C9", "A5", 3, 4, true)]
    [TestCase("B7:C9", "A5", 3, 4, false)]
    [TestCase("C7:D9", "A5", 3, 4, true)]
    [Issue("354")]
    public void Insert_of_a_table_does_not_write_if_a_different_table_is_in_the_way(string otherAddress, string origin, int width, int count, bool createTable)
    {
        using var wb = CreateWorkbook("E1:E3", otherAddress);
        var ws = wb.Worksheet(1);
        var other = wb.Table("Other");
        other.ShowHeaderRow = false;
        other.DataRange!.FirstColumn().Clear(XLClearOptions.Contents);
        ws.Cell(origin).FormulaA1 = "1+1";
        wb.RecalculateAllFormulas();
        var state = GetState(wb);
        using var data = new DataTable();
        foreach (var column in Enumerable.Range(1, width))
            data.Columns.Add($"New{column}", typeof(int));

        foreach (var row in Enumerable.Range(1, count))
            data.Rows.Add(Enumerable.Repeat((object)row, width).ToArray());

        Assert.Throws<InvalidOperationException>(() => ws.Cell(origin).InsertTable(data, "New", createTable));

        Assert.AreEqual(state, GetState(wb));
        Assert.AreEqual("1+1", ws.Cell(origin).FormulaA1);
        AssertCanLoad(wb);
    }

    [Test]
    [Issue("354")]
    public void Insert_of_a_table_does_not_write_if_a_filter_or_an_array_formula_is_in_the_way([Values] bool isFilter)
    {
        using var wb = CreateWorkbook("E1:E3", "E6:E8");
        var ws = wb.Worksheet(1);
        if (isFilter)
            ws.Range("B2:C4").SetAutoFilter();
        else
            ws.Range("B3:C4").FormulaArrayA1 = "1+1";

        wb.RecalculateAllFormulas();
        var state = GetState(wb);

        // The data row of the table would move only one column of the array formula.
        Assert.Throws<InvalidOperationException>(() => ws.Cell(isFilter ? "B2" : "B1").InsertTable(Array.Empty<Item>(), createTable: false));

        Assert.AreEqual(state, GetState(wb));
    }

    [Test]
    [Issue("354")]
    public void Insert_of_a_table_without_records_moves_a_table_below()
    {
        using var wb = CreateWorkbook("E1:E3", "B6:B8");
        var ws = wb.Worksheet(1);

        Assert.AreEqual("B5:B6", ws.Cell("B5").InsertTable(Array.Empty<Item>()).RangeAddress.ToString());

        Assert.AreEqual("B7:B9", wb.Table("Other").RangeAddress.ToString());
        AssertCanLoad(wb);
    }

    private sealed record Item(int Number);

    private static XLWorkbook CreateWorkbook(string address, string otherAddress, Action<IXLWorksheet> prepare = null)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        foreach (var cell in ws.Range("A1:F12").Cells())
            cell.Value = cell.Address.ToString();

        prepare?.Invoke(ws);
        ws.Range(address).CreateTable("T");
        ws.Range(otherAddress).CreateTable("Other");
        return wb;
    }

    private static void AssertThrowsWithoutChange(XLWorkbook wb, Action change)
    {
        var state = GetState(wb);
        var exception = Assert.Throws<InvalidOperationException>(() => change())!;
        StringAssert.IsMatch("^The operation would (put the|move only some cells of the) ", exception.Message);
        Assert.AreEqual(state, GetState(wb));
        AssertCanLoad(wb);
    }

    private static string GetState(XLWorkbook wb)
    {
        var ws = wb.Worksheet(1);
        return string.Join(' ', ws.Tables.OrderBy(table => table.Name).Select(table => $"{table.Name}={table.RangeAddress}/{table.ShowTotalsRow}")) + Environment.NewLine +
               $"Filter={ws.AutoFilter.IsEnabled}/{ws.AutoFilter.Range?.RangeAddress}" + Environment.NewLine +
               string.Join(' ', ws.CellsUsed().Select(cell => $"{cell.Address}={cell.Value}"));
    }

    private static void AssertCanLoad(XLWorkbook wb)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms);
        using var loaded = new XLWorkbook(ms);
        Assert.AreEqual(wb.Worksheet(1).Tables.Count(), loaded.Worksheet(1).Tables.Count());
    }
}
