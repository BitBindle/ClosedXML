using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters;

/// <summary>
/// A filter hides only the rows below its header row. A shift of cells can move the filter, but not the rows. A row that
/// is no longer in the filter must be visible, because no filter can show it again. An insert or a delete through a range of
/// full rows also moves the rows, so the hidden rows move with the filter.
/// </summary>
[TestFixture]
[Issue("198")]
public class FilterRowShiftTests
{
    // The filter has the cells B2:B5 with the values "b", "a" and "b". The condition hides the rows 3 and 5.
    private static readonly TestCaseData[] Shifts = new (string Name, Action<IXLWorksheet> Shift, string Filter, int[] HiddenRows)[]
    {
        ("delete of a cell", ws => ws.Range("B3").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B4", [3]),
        ("delete of two cells", ws => ws.Range("B4:B5").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B3", [3]),
        ("delete of a cell above", ws => ws.Range("B1").Delete(XLShiftDeletedCells.ShiftCellsUp), "B1:B4", [3]),
        ("delete of two cells above", ws => { ws.Row(1).InsertRowsAbove(2); ws.Range("B1:B2").Delete(XLShiftDeletedCells.ShiftCellsUp); }, "B2:B5", [5]),
        ("delete of the cells one by one", ws => ws.Range("B2:B5").Rows().Delete(), null, []),
        ("delete of full rows one by one", ws => ws.Range("A3:XFD4").Rows().Delete(), "B2:B3", [3]),
        ("delete of cells in another column", ws => ws.Range("C1:C3").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B5", [3, 5]),
        ("insert of a cell above", ws => ws.Range("B1").InsertRowsAbove(1), "B3:B6", [5]),
        ("insert of many cells above", ws => ws.Range("B2").InsertRowsAbove(5), "B7:B10", []),
        ("insert of a cell in the filter", ws => ws.Range("B4").InsertRowsAbove(1), "B2:B6", [3, 5]),
        ("insert of cells of full rows", ws => ws.Range("A1:XFD1").InsertRowsAbove(1), "B3:B6", [4, 6]),
        ("delete of a row above", ws => ws.Row(1).Delete(), "B1:B4", [2, 4]),
        ("delete of a hidden row", ws => ws.Row(3).Delete(), "B2:B4", [4]),
        ("insert of rows above", ws => ws.Row(1).InsertRowsAbove(4), "B6:B9", [7, 9]),
        ("insert of rows in the filter", ws => ws.Row(4).InsertRowsBelow(2), "B2:B7", [3, 7]),
        ("insert of a row below a hidden row", ws => ws.Row(3).InsertRowsBelow(1), "B2:B6", [3, 4, 6]),
        ("insert of rows below the filter", ws => ws.Row(5).InsertRowsBelow(2), "B2:B5", [3, 5]),
        ("insert of rows above the row below the filter", ws => ws.Row(6).InsertRowsAbove(1), "B2:B5", [3, 5])
    }.SelectMany(x => new[] { false, true }.Select(isTable =>
        new TestCaseData(isTable, x.Shift, x.Filter, x.HiddenRows).SetArgDisplayNames(isTable ? "table" : "sheet", x.Name))).ToArray();

    // A delete can't remove the header row of a table without the rest of the table.
    private static readonly TestCaseData[] DeletesOfHeaderRow = new (string Name, Action<IXLWorksheet> Shift, string Filter, int[] HiddenRows)[]
    {
        ("delete of the header cell", ws => ws.Range("B2").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B4", [3]),
        ("delete of cells of full rows", ws => ws.Range("A2:XFD3").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B3", [3]),
        ("delete of the full header row", ws => ws.Range("A2:XFD2").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B4", [4]),
        ("delete of the full header row one by one", ws => ws.Range("A2:XFD2").Rows().Delete(), "B2:B4", [4]),
        ("delete of the header row", ws => ws.Row(2).Delete(), "B2:B4", [4]),
        ("delete of many rows", ws => ws.Rows(1, 3).Delete(), "B1:B2", [2])
    }.Select(x => new TestCaseData(false, x.Shift, x.Filter, x.HiddenRows).SetArgDisplayNames("sheet", x.Name)).ToArray();

    [TestCaseSource(nameof(Shifts))]
    [TestCaseSource(nameof(DeletesOfHeaderRow))]
    public void Row_outside_of_the_filter_is_visible(bool isTable, Action<IXLWorksheet> shift, string expectedFilter, int[] expectedHiddenRows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, isTable);
        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));

        shift(ws);

        var filter = isTable ? ws.Tables.SingleOrDefault()?.AutoFilter : ws.AutoFilter;
        Assert.AreEqual(expectedFilter, filter?.Range?.RangeAddress.ToString());
        CollectionAssert.AreEqual(expectedHiddenRows, GetHiddenRows(ws));
        using var stream = new MemoryStream();
        wb.SaveAs(stream, validate: true);

        filter?.Clear();
        Assert.IsEmpty(GetHiddenRows(ws));
    }

    [Test]
    public void Row_that_the_user_hides_outside_of_the_filter_stays_hidden()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, false);
        ws.Row(2).Hide();
        ws.Row(6).Hide();

        ws.Range("B3:B4").Delete(XLShiftDeletedCells.ShiftCellsUp);

        CollectionAssert.AreEqual(new[] { 2, 3, 6 }, GetHiddenRows(ws));
    }

    [Test]
    [Issue("277")]
    public void Row_that_the_user_hides_below_the_filter_moves_with_a_delete_of_full_rows([Values] bool isOneByOne)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, false);
        ws.Row(7).Hide();

        if (isOneByOne)
            ws.Range("A3:XFD4").Rows().Delete();
        else
            ws.Range("A3:XFD4").Delete(XLShiftDeletedCells.ShiftCellsUp);

        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));
    }

    [Test]
    public void Filter_without_a_condition_does_not_show_a_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("B2:B5").SetAutoFilter();
        ws.Row(5).Hide();

        ws.Range("B3").Delete(XLShiftDeletedCells.ShiftCellsUp);

        CollectionAssert.AreEqual(new[] { 5 }, GetHiddenRows(ws));
    }

    [Test]
    public void Row_in_another_filter_stays_hidden()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, false);
        ws.Cell("D2").InsertData(new[] { "Name", "b", "a", "b" });
        ws.Range("D2:D5").CreateTable("T").AutoFilter.Column(1).EqualTo("a");

        ws.Range("B2:B3").Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual("B2:B3", ws.AutoFilter.Range.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));
    }

    private static readonly TestCaseData[] DeletesOfOneFilter = new (string Name, Action<IXLWorksheet> Delete, int[] HiddenRows)[]
    {
        ("sheet, cells", ws => ws.Range("B2:B5").Delete(XLShiftDeletedCells.ShiftCellsUp), [3, 5]),
        ("sheet, cells one by one", ws => ws.Range("B2:B5").Rows().Delete(), [3, 5]),
        ("sheet, column", ws => ws.Column("B").Delete(), [3, 5]),
        ("table, cells", ws => ws.Range("D2:D5").Delete(XLShiftDeletedCells.ShiftCellsUp), [3, 5]),
        ("table, column", ws => ws.Column("D").Delete(), [3, 5]),
        ("the two filters", ws => ws.Range("B2:D5").Delete(XLShiftDeletedCells.ShiftCellsUp), []),
        ("the two filters, columns", ws => ws.Range("B2:D5").Delete(XLShiftDeletedCells.ShiftCellsLeft), [])
    }.Select(x => new TestCaseData(x.Delete, x.HiddenRows).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(DeletesOfOneFilter))]
    public void Row_in_another_filter_stays_hidden_after_the_delete_of_a_filter(Action<IXLWorksheet> delete, int[] expectedHiddenRows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, false);
        ws.Cell("D2").InsertData(new[] { "Name", "b", "a", "b" });
        ws.Range("D2:D5").CreateTable("T").AutoFilter.Column(1).EqualTo("a");

        delete(ws);

        CollectionAssert.AreEqual(expectedHiddenRows, GetHiddenRows(ws));
    }

    [Test]
    public void Row_of_a_deleted_filter_stays_hidden_if_the_next_filter_gets_the_row([Values] bool isOneByOne)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        ws.Range("B6").Clear();
        ws.Cell("B7").InsertData(new[] { "Name", "a", "a" });
        ws.Range("B7:B9").SetAutoFilter().Column(1).EqualTo("a");
        var range = ws.Range("B2:B6");

        // The filter moves to B2:B4. Row 3 was a row of the table and is now a row of the filter. Row 5 is in no filter.
        if (isOneByOne)
            range.Rows().Delete();
        else
            range.Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual("B2:B4", ws.AutoFilter.Range.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 3 }, GetHiddenRows(ws));
    }

    [Test]
    public void Delete_of_all_cells_of_the_sheet_shows_the_rows_of_the_filter([Values] XLShiftDeletedCells shift)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, false);

        ws.Range(1, 1, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber).Delete(shift);

        Assert.IsEmpty(GetHiddenRows(ws));
    }

    private static readonly TestCaseData[] ChangesWithTwoSteps = new (string Name, Action<IXLTable> Change, string Table, int[] HiddenRows)[]
    {
        ("resize to more rows", table => table.Resize(table.Worksheet.Range("B2:B8")), "B2:B8", [3, 5, 11, 13]),
        ("hide and show the header row", table => { table.ShowHeaderRow = false; table.ShowHeaderRow = true; }, "B2:B6", [3, 5, 11, 13]),
        ("resize to fewer rows", table => table.Resize(table.Worksheet.Range("B2:B5")), "B2:B5", [3, 13]),
        ("resize to other rows", table => table.Resize(table.Worksheet.Range("B2:B4")), "B2:B4", [3, 13])
    }.SelectMany(x => new[] { false, true }.Select(isTable =>
        new TestCaseData(isTable, x.Change, x.Table, x.HiddenRows).SetArgDisplayNames(isTable ? "table" : "sheet", x.Name))).ToArray();

    [TestCaseSource(nameof(ChangesWithTwoSteps))]
    public void Filter_below_a_table_keeps_the_rows_that_it_has_after_the_last_step(bool isTable, Action<IXLTable> change, string expectedTable, int[] expectedHiddenRows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        ws.Cell("B6").Clear();
        var table = ws.Table("T");
        table.ShowTotalsRow = true;
        ws.Cell("B10").InsertData(new[] { "Name", "b", "a", "b" });
        var range = ws.Range("B10:B13");
        var filter = isTable ? range.CreateTable("Below").AutoFilter : range.SetAutoFilter();
        filter.Column(1).EqualTo("a");
        CollectionAssert.AreEqual(new[] { 3, 5, 11, 13 }, GetHiddenRows(ws));

        change(table);

        Assert.AreEqual(expectedTable, table.RangeAddress.ToString());
        CollectionAssert.AreEqual(expectedHiddenRows, GetHiddenRows(ws));
    }

    private static readonly TestCaseData[] DeletesOfManyRows = new (string Name, Action<IXLTable> Delete)[]
    {
        ("cells together", table => table.Worksheet.Range("B4:B8").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("rows of a range", table => table.Worksheet.Range("B4:B8").Rows().Delete()),
        ("rows of a table", table => table.DataRange.Rows(2, 6).Delete()),
        ("other data", table => table.ReplaceData(new[] { "x" })),
        ("other data without a type", table => table.ReplaceData((System.Collections.IEnumerable)new object[] { "x" }))
    }.Select(x => new TestCaseData(x.Delete).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(DeletesOfManyRows))]
    public void Row_that_the_filter_only_crosses_stays_hidden(Action<IXLTable> delete)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("B2").InsertTable(Enumerable.Range(1, 6).Select(x => x.ToString()), "T", true);
        ws.Cell("B12").InsertData(new[] { "Name", "a", "b" });
        ws.Range("B12:B14").SetAutoFilter().Column(1).EqualTo("a");
        ws.Row(10).Hide();
        CollectionAssert.AreEqual(new[] { 10, 14 }, GetHiddenRows(ws));

        delete(table);

        Assert.AreEqual("B7:B9", ws.AutoFilter.Range.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 10 }, GetHiddenRows(ws));
    }

    private static readonly TestCaseData[] ChangesOfTableWithoutHeaderRow = new (string Name, Action<IXLWorksheet> Change, int[] HiddenRows)[]
    {
        ("the two filters", ws => ws.Range("B2:D5").Delete(XLShiftDeletedCells.ShiftCellsUp), []),
        ("the two filters, one by one", ws => ws.Range("B2:D5").Rows().Delete(), []),
        ("the two filters, columns", ws => ws.Range("B2:D5").Delete(XLShiftDeletedCells.ShiftCellsLeft), []),
        ("the two columns", ws => ws.Columns("B,D").Delete(), []),
        ("all columns", ws => ws.Columns().Delete(), []),
        ("table", ws => ws.Range("D3:D5").Delete(XLShiftDeletedCells.ShiftCellsUp), [3, 5]),
        ("sheet", ws => ws.Range("B2:B5").Delete(XLShiftDeletedCells.ShiftCellsUp), [3, 5]),
        ("sheet, and then the table", ws => { ws.Range("B2:B5").Delete(XLShiftDeletedCells.ShiftCellsUp); ws.Range("D3:D5").Delete(XLShiftDeletedCells.ShiftCellsUp); }, [])
    }.Select(x => new TestCaseData(x.Change, x.HiddenRows).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(ChangesOfTableWithoutHeaderRow))]
    public void Rows_of_a_deleted_table_without_a_header_row_are_visible(Action<IXLWorksheet> delete, int[] expectedHiddenRows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, false);
        ws.Cell("D2").InsertData(new[] { "Name", "b", "a", "b" });
        var table = ws.Range("D2:D5").CreateTable("T");
        table.AutoFilter.Column(1).EqualTo("a");
        table.ShowHeaderRow = false;
        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));

        delete(ws);

        CollectionAssert.AreEqual(expectedHiddenRows, GetHiddenRows(ws));
    }

    [Test]
    public void Header_row_of_a_table_without_an_autofilter_does_not_show_a_row()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        ws.Row(4).Hide();
        var table = ws.Table("T");
        table.ShowAutoFilter = false;

        table.ShowHeaderRow = false;
        table.ShowHeaderRow = true;

        Assert.AreEqual("B2:B5", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 3, 4, 5 }, GetHiddenRows(ws));
    }

    // The filter has the last four rows of the sheet. The condition hides the second row and the last row of these rows. The
    // other filter has the first three of these rows, and its condition hides the second row. The user hides a row above. The
    // numbers of the hidden rows are relative to the last row of the sheet.
    private static readonly TestCaseData[] InsertsAtTheEndOfTheSheet = new (string Name, Action<IXLWorksheet> Insert, int FilterRows, int[] HiddenRows)[]
    {
        ("one cell", ws => ws.Range("B1").InsertRowsAbove(1), 3, [-10, -2, 0]),
        ("two cells", ws => ws.Range("B1").InsertRowsAbove(2), 2, [-10, -2, 0]),
        ("three cells", ws => ws.Range("B1").InsertRowsAbove(3), 1, [-10, -2]),
        ("four cells", ws => ws.Range("B1").InsertRowsAbove(4), 0, [-10, -2]),
        ("one row of the two filters", ws => ws.Range("B1:D1").InsertRowsAbove(1), 3, [-10, 0]),
        ("two rows of the two filters", ws => ws.Range("B1:D1").InsertRowsAbove(2), 2, [-10, 0]),
        ("three rows of the two filters", ws => ws.Range("B1:D1").InsertRowsAbove(3), 1, [-10]),
        ("four rows of the two filters", ws => ws.Range("B1:D1").InsertRowsAbove(4), 0, [-10]),
        ("cells of full rows, partly", ws => ws.Range("A1:XFD1").InsertRowsAbove(2), 2, [-8, 0]),
        ("cells of full rows, fully", ws => ws.Range("A1:XFD1").InsertRowsAbove(4), 0, [-6]),
        ("one sheet row", ws => ws.Row(1).InsertRowsAbove(1), 3, [-9, -1]),
        ("two sheet rows", ws => ws.Row(1).InsertRowsAbove(2), 2, [-8, 0]),
        ("four sheet rows", ws => ws.Row(1).InsertRowsAbove(4), 0, [-6]),
        ("eight sheet rows", ws => ws.Row(1).InsertRowsAbove(8), 0, [-2]),
        ("columns to the right, one filter", ws => ws.Range("D1:D1048576").InsertColumnsBefore(XLHelper.MaxColumnNumber - 3), 4, [-10, -2, 0]),
        ("columns to the right, two filters", ws => ws.Range("B1:B1048576").InsertColumnsBefore(XLHelper.MaxColumnNumber - 1), 0, [-10])
    }.SelectMany(x => new[] { "sheet", "table", "table without a header row" }.Select(kind =>
        new TestCaseData(kind, x.Insert, x.FilterRows, x.HiddenRows).SetArgDisplayNames(kind, x.Name))).ToArray();

    [TestCaseSource(nameof(InsertsAtTheEndOfTheSheet))]
    [Issue("205")]
    public void Row_of_a_filter_that_an_insert_moves_out_of_the_sheet_is_visible(string kind, Action<IXLWorksheet> insert, int filterRows, int[] expectedHiddenRows)
    {
        const int last = XLHelper.MaxRowNumber;
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell(last - 3, 2).InsertData(new[] { "Name", "b", "a", "b" });
        var range = ws.Range(last - 3, 2, last, 2);
        var table = kind == "sheet" ? null : range.CreateTable("T");
        var filter = table?.AutoFilter ?? range.SetAutoFilter();
        filter.Column(1).EqualTo("a");
        ws.Cell(last - 3, 4).InsertData(new[] { "Name", "b", "a" });
        ws.Range(last - 3, 4, last - 1, 4).CreateTable("Other").AutoFilter.Column(1).EqualTo("a");
        ws.Row(last - 10).Hide();
        table?.SetShowHeaderRow(kind == "table");
        CollectionAssert.AreEqual(new[] { -10, -2, 0 }, GetHiddenRowsAtTheEnd());

        insert(ws);

        var filterRange = table is null ? ws.AutoFilter.Range : ws.Tables.SingleOrDefault(t => t.Name == "T")?.AsRange();
        Assert.AreEqual(kind == "table without a header row" ? Math.Max(filterRows - 1, 0) : filterRows, filterRange?.RowCount() ?? 0);
        CollectionAssert.AreEqual(expectedHiddenRows, GetHiddenRowsAtTheEnd());

        int[] GetHiddenRowsAtTheEnd() => Enumerable.Range(-20, 21).Where(row => ws.Row(last + row).IsHidden).ToArray();
    }

    [Test]
    public void New_header_row_is_visible()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        var table = ws.Table("T");
        table.ShowHeaderRow = false;
        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));
        ws.Cell("B2").Value = "above";

        table.ShowHeaderRow = true;

        Assert.AreEqual("B3:B6", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 5 }, GetHiddenRows(ws));
    }

    [Test]
    public void Row_below_the_data_of_a_table_with_a_totals_row_is_visible()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        ws.Table("T").ShowTotalsRow = true;

        ws.Range("B4").Delete(XLShiftDeletedCells.ShiftCellsUp);

        // The totals row is now row 5.
        Assert.AreEqual("B2:B5", ws.Table("T").RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 3 }, GetHiddenRows(ws));
    }

    private static readonly TestCaseData[] ChangesOfTotalsRow = new (string Name, Action<IXLTable> Change, string Table, int[] HiddenRows)[]
    {
        ("hide", table => table.ShowTotalsRow = false, "B2:B5", [3, 5]),
        ("hide and show", table => { table.ShowTotalsRow = false; table.ShowTotalsRow = true; }, "B2:B6", [3, 5]),
        ("resize to more rows", table => table.Resize(table.Worksheet.Range("B2:B8")), "B2:B8", [3, 5]),
        ("delete of the row", table => table.Worksheet.Row(6).Delete(), "B2:B5", [3, 5]),
        ("delete of the cell", table => table.Worksheet.Range("B6").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B5", [3, 5]),
        ("delete of the last two cells", table => table.Worksheet.Range("B5:B6").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:B4", [3]),
        ("delete of the last two cells one by one", table => table.Worksheet.Range("B5:B6").Rows().Delete(), "B2:B4", [3]),
        ("delete of the row and then of a cell", table => { table.Worksheet.Range("B6").Delete(XLShiftDeletedCells.ShiftCellsUp); table.Worksheet.Range("B3").Delete(XLShiftDeletedCells.ShiftCellsUp); }, "B2:B4", [3]),
        ("delete of the row, Reapply", table => { table.Worksheet.Range("B6").Delete(XLShiftDeletedCells.ShiftCellsUp); table.AutoFilter.Reapply(); }, "B2:B5", [3, 5]),
        ("delete of the row, Clear", table => { table.Worksheet.Range("B6").Delete(XLShiftDeletedCells.ShiftCellsUp); table.AutoFilter.Clear(); }, "B2:B5", []),
        ("resize to fewer rows", table => table.Resize(table.Worksheet.Range("B2:B4")), "B2:B4", [3])
    }.Select(x => new TestCaseData(x.Change, x.Table, x.HiddenRows).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(ChangesOfTotalsRow))]
    public void Last_data_row_keeps_its_state_after_a_change_of_the_totals_row(Action<IXLTable> change, string expectedTable, int[] expectedHiddenRows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        var table = ws.Table("T");
        table.ShowTotalsRow = true;
        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));

        change(table);

        Assert.AreEqual(expectedTable, table.RangeAddress.ToString());
        CollectionAssert.AreEqual(expectedHiddenRows, GetHiddenRows(ws));
    }

    [Test]
    public void Delete_of_the_cells_of_a_table_one_by_one_shows_the_rows()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        ws.Table("T").ShowTotalsRow = true;

        ws.Range("B2:B6").Rows().Delete();

        Assert.IsEmpty(ws.Tables);
        Assert.IsEmpty(GetHiddenRows(ws));
    }

    [Test]
    public void New_rows_above_the_first_data_row_keep_the_state_of_the_rows([Values] bool hasHeaderRow)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        var table = ws.Table("T");
        table.ShowHeaderRow = hasHeaderRow;

        table.DataRange.InsertRowsAbove(1);

        Assert.AreEqual(hasHeaderRow ? "B2:B6" : "B3:B6", table.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { 3, 5 }, GetHiddenRows(ws));
    }

    /// <summary>
    /// Excel 16 shows the rows when a delete removes the only column with a condition.
    /// </summary>
    [Test]
    [Issue("221")]
    public void Delete_of_the_last_column_with_a_condition_shows_the_rows([Values] bool isTable, [Values] bool isOtherCondition, [Values] bool isFullColumn)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B2").InsertData(new object[] { ("Name", "Number"), ("b", "1"), ("a", "1"), ("b", "1"), ("below", "1") });
        ws.Row(7).Hide();
        var range = ws.Range("B2:C5");
        var filter = isTable ? range.CreateTable("T").AutoFilter : range.SetAutoFilter();
        filter.Column(1).EqualTo("a");
        if (isOtherCondition)
            filter.Column(2).EqualTo("1");

        ws.Cell("E1").FormulaA1 = "SUBTOTAL(103,C2:C6)";
        Assert.AreEqual(3, ws.Cell("E1").Value);

        if (isFullColumn)
            ws.Column("B").Delete();
        else
            ws.Range("B1:B20").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        // The other condition can still show the rows, so they stay hidden.
        CollectionAssert.AreEqual(isOtherCondition ? new[] { 3, 5, 7 } : new[] { 7 }, GetHiddenRows(ws));
        Assert.AreEqual(isOtherCondition ? 3 : 5, ws.Cell("D1").Value);
    }

    [Test]
    public void Formula_uses_a_row_that_becomes_visible()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb, true);
        ws.Cell("D1").FormulaA1 = "SUBTOTAL(103,B2:B6)";
        Assert.AreEqual(3, ws.Cell("D1").Value);

        ws.Table("T").Resize(ws.Range("B2:B4"));

        CollectionAssert.AreEqual(new[] { 3 }, GetHiddenRows(ws));
        Assert.AreEqual(4, ws.Cell("D1").Value);
    }

    private static IXLWorksheet AddFilter(XLWorkbook wb, bool isTable)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("B2").InsertData(new[] { "Name", "b", "a", "b", "below" });
        var range = ws.Range("B2:B5");
        var filter = isTable ? range.CreateTable("T").AutoFilter : range.SetAutoFilter();
        filter.Column(1).EqualTo("a");
        return ws;
    }

    private static int[] GetHiddenRows(IXLWorksheet ws)
    {
        return Enumerable.Range(1, 15).Where(row => ws.Row(row).IsHidden).ToArray();
    }
}
