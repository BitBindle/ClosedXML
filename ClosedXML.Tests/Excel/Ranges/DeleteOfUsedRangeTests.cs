using System;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using ClosedXML.Excel;
using ClosedXML.Excel.Drawings;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Ranges;

/// <summary>
/// A delete can remove all cells of a table, a filter or a picture anchor. The file must stay valid.
/// </summary>
[TestFixture]
[Issue("177")]
public class DeleteOfUsedRangeTests
{
    private static readonly Action<IXLWorksheet>[] Deletes =
    {
        ws => ws.Rows(2, 4).Delete(),
        ws => ws.Columns(2, 3).Delete(),
        ws => ws.Range("B2:C4").Delete(XLShiftDeletedCells.ShiftCellsUp),
        ws => ws.Range("A1:D5").Delete(XLShiftDeletedCells.ShiftCellsLeft),
    };

    [TestCaseSource(nameof(Deletes))]
    public void Delete_of_all_cells_of_table_removes_table(Action<IXLWorksheet> delete)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertTable(new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } }, "Data");
        ws.Cell("G9").InsertTable(new[] { new { A = 1, B = 2 } }, "Other");

        delete(ws);

        Assert.AreEqual("Other", ws.Tables.Single().Name);
        SaveAndLoad(wb, loaded => Assert.AreEqual("Other", loaded.Tables.Single().Name));
    }

    [Test]
    public void Delete_of_all_cells_of_loaded_table_removes_table_part()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet("Sheet1").Cell("B2").InsertTable(new[] { new { A = 1, B = 2 } }, "Data");
            wb.SaveAs(stream);
        }

        using (var wb = new XLWorkbook(stream))
        {
            wb.Worksheet(1).Rows(2, 3).Delete();
            SaveAndLoad(wb, loaded => Assert.IsEmpty(loaded.Tables));
        }
    }

    [TestCaseSource(nameof(Deletes))]
    public void Delete_of_all_cells_of_print_area_removes_print_area(Action<IXLWorksheet> delete)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.PrintAreas.Add("B2:C4");

        delete(ws);

        Assert.IsEmpty(ws.PageSetup.PrintAreas);
        SaveAndLoad(wb, loaded => Assert.IsEmpty(loaded.PageSetup.PrintAreas));
    }

    [Test]
    public void Delete_of_one_print_area_keeps_the_other()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.PrintAreas.Add("B2:C4");
        ws.PageSetup.PrintAreas.Add("B6:C9");

        ws.Rows(2, 4).Delete();

        SaveAndLoad(wb, loaded => Assert.AreEqual("$B$3:$C$6", loaded.PageSetup.PrintAreas.Single().RangeAddress.ToString()));
    }

    [TestCase(XLShiftDeletedCells.ShiftCellsUp, "B5:C7")]
    [TestCase(XLShiftDeletedCells.ShiftCellsLeft, "D2:E4")]
    public void Delete_of_print_area_keeps_next_area_with_same_size(XLShiftDeletedCells shift, string next)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.PrintAreas.Add("B2:C4");
        ws.PageSetup.PrintAreas.Add(next);

        ws.Range("B2:C4").Delete(shift);

        SaveAndLoad(wb, loaded => Assert.AreEqual("$B$2:$C$4", loaded.PageSetup.PrintAreas.Single().RangeAddress.ToString()));
    }

    [Test]
    public void Delete_shows_only_rows_that_a_condition_can_hide(
        [Values] bool isTable, [Values] bool hasCondition, [Values] bool isLoaded)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cell("B2").InsertData(new[] { ("Name", "Value"), ("a", "1"), ("b", "2") });
            var range = ws.Range("B2:C4");
            var filter = isTable ? range.CreateTable("Data").AutoFilter : range.SetAutoFilter();
            if (hasCondition)
                filter.Column(1).EqualTo("a");
            else
                ws.Row(4).Hide();

            Assert.IsTrue(ws.Row(4).IsHidden);
            if (!isLoaded)
                DeleteFilter(ws);

            wb.SaveAs(stream);
        }

        if (isLoaded)
        {
            using var wb = new XLWorkbook(stream);
            DeleteFilter(wb.Worksheet(1));
        }

        void DeleteFilter(IXLWorksheet ws)
        {
            ws.Columns(2, 3).Delete();
            Assert.AreEqual(!hasCondition, ws.Row(4).IsHidden);
        }
    }

    [Test]
    public void Print_area_after_deleted_table_still_moves()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("B2").InsertTable(new[] { new { A = 1 } });
        table.AppendData(new[] { new { A = 2 } });
        ws.PageSetup.PrintAreas.Add("B5:B7");

        ws.Range("2:4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("B3:B5", ws.PageSetup.PrintAreas.Single().RangeAddress.ToString());
    }

    [Test]
    public void Delete_of_filter_columns_does_not_format_cells_of_other_columns([Values] bool isTable)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertData(new[] { ("Name", "Value"), ("a", "1"), ("b", "2") });
        ws.Column(6).Style.Fill.BackgroundColor = XLColor.Red;
        var range = ws.Range("B2:C4");
        (isTable ? range.CreateTable("Data").AutoFilter : range.SetAutoFilter()).Column(1).EqualTo("a");

        ws.Columns(2, 3).Delete();

        Assert.AreEqual(XLColor.Red, ws.Cell("D2").Style.Fill.BackgroundColor);
        Assert.AreNotEqual(XLColor.Red, ws.Cell("E2").Style.Fill.BackgroundColor);
    }

    [Test]
    public void Delete_removes_conditions_of_disabled_filter()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb);
        ws.AutoFilter.IsEnabled = false;

        ws.Range("B2:C4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Range("F1:G3").SetAutoFilter().Reapply();

        Assert.IsFalse(ws.Row(2).IsHidden || ws.Row(3).IsHidden);
    }

    [Test]
    public void New_table_at_address_of_deleted_table_is_valid()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var data = new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } };
        var deletedTable = ws.Cell("B2").InsertTable(data, "Data");
        ws.Range("B2:C4").Delete(XLShiftDeletedCells.ShiftCellsUp);

        var newTable = ws.Cell("B2").InsertTable(data, "Data");

        Assert.AreNotSame(deletedTable, newTable);
        SaveAndLoad(wb, loaded => Assert.AreEqual("B2:C4", loaded.Tables.Single().RangeAddress.ToString()));
    }

    [Test]
    public void New_table_at_old_address_of_moved_table_keeps_the_moved_table()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var data = new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } };
        var movedTable = ws.Cell("B2").InsertTable(data, "Moved");
        ws.Row(1).InsertRowsAbove(10);

        ws.Cell("B2").InsertTable(data, "New");
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("Moved", movedTable.Name);
        SaveAndLoad(wb, loaded => CollectionAssert.AreEquivalent(
            new[] { "Moved B13:C15", "New B3:C5" },
            loaded.Tables.Select(table => $"{table.Name} {table.RangeAddress}")));
    }

    [Test]
    public void Table_that_moves_to_the_address_of_removed_table_still_moves()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var data = new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } };
        ws.Cell("B2").InsertTable(data, "Removed");
        var movedTable = ws.Cell("B12").InsertTable(data, "Moved");
        ws.Tables.Remove("Removed");

        ws.Rows(5, 7).Delete();
        ws.Range("B2:C8").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreEqual("B2:C4", movedTable.RangeAddress.ToString());
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("B3:C5", movedTable.RangeAddress.ToString());
    }

    [Test]
    public void Table_moves_after_unlisted_table_gets_its_address([Values] bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertData(new[] { ("A", "B"), ("1", "2"), ("3", "4"), ("5", "6") });
        var unlisted = ws.Range("B2:C5").AsTable("Unlisted");
        if (isRemoved)
        {
            ws.Tables.Add(unlisted);
            ws.Tables.Remove("Unlisted");
        }

        var table = ws.Range("B2:C4").CreateTable("Data");

        ws.Row(5).Delete();
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("B3:C5", table.RangeAddress.ToString());
        SaveAndLoad(wb, loaded => Assert.AreEqual("B3:C5", loaded.Tables.Single().RangeAddress.ToString()));
        GC.KeepAlive(unlisted);
    }

    [Test]
    public void New_table_at_address_of_removed_table_has_its_own_fields()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var removed = ws.Cell("B2").InsertTable(new[] { new { A = 1, B = 2 } }, "Removed");
        Assert.AreEqual(2, removed.Fields.Count());
        ws.Tables.Remove("Removed");

        var table = ws.Cell("B2").InsertTable(new[] { new { C = 1, D = 2 } }, "Data");

        Assert.AreNotSame(removed, table);
        SaveAndLoad(wb, loaded => CollectionAssert.AreEqual(new[] { "C", "D" }, loaded.Tables.Single().Fields.Select(field => field.Name)));
    }

    [Test]
    public void Delete_of_table_with_totals_row_and_condition_in_first_row_removes_table([Values] bool isOneDelete)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { new { A = "a" }, new { A = "b" } }, "Data");
        table.ShowTotalsRow = true;
        table.AutoFilter.Column(1).EqualTo("a");
        ws.Row(4).Height = 30;

        if (isOneDelete)
        {
            ws.Range("A1:A4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        }
        else
        {
            ws.Rows(1, 4).Delete();
        }

        Assert.IsFalse(ws.Rows(1, 4).Any(row => row.IsHidden));
        SaveAndLoad(wb, loaded => Assert.IsEmpty(loaded.Tables));
    }

    [Test]
    public void Delete_changes_print_area_of_only_one_sheet([Values] bool isDeleteInCopy)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.PrintAreas.Add("B2:C4");
        var copy = ws.CopyTo("Copy");

        (isDeleteInCopy ? copy : ws).Rows(2, 4).Delete();

        SaveAndLoad(wb, loaded =>
        {
            var (deleted, kept) = isDeleteInCopy ? ("Copy", "Sheet1") : ("Sheet1", "Copy");
            Assert.IsEmpty(loaded.Workbook.Worksheet(deleted).PageSetup.PrintAreas);
            Assert.AreEqual("B2:C4", loaded.Workbook.Worksheet(kept).PageSetup.PrintAreas.Single().RangeAddress.ToString(XLReferenceStyle.A1, false).Replace("$", ""));
        });
    }

    [Test]
    public void Ranges_that_move_to_the_address_of_deleted_range_still_move()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.PrintAreas.Add("B2:C4");
        ws.PageSetup.PrintAreas.Add("B5:C7");
        ws.Range("B5:C7").SetAutoFilter();

        ws.Range("B2:C4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("B3:C5", ws.PageSetup.PrintAreas.Single().RangeAddress.ToString());
        Assert.AreEqual("B3:C5", ws.AutoFilter.Range.RangeAddress.ToString());
    }

    [Test]
    public void Merged_range_and_formats_that_move_to_the_address_of_deleted_range_still_move()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Range("B5:C7").Merge();
        ws.Range("B5:C7").AddConditionalFormat().WhenIsTrue("TRUE").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("B2:C4").AddConditionalFormat().WhenIsTrue("TRUE").Fill.SetBackgroundColor(XLColor.Blue);

        ws.Range("B2:C4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("B3:C5", ws.MergedRanges.Single().RangeAddress.ToString());
        Assert.AreEqual("B3:C5", ws.ConditionalFormats.Single().Ranges.Single().RangeAddress.ToString());
    }

    [Test]
    public void Range_has_its_own_address_after_two_ranges_get_the_same_address()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Range("B5:C7").SetAutoFilter();
        ws.Range("B2:C4").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.PageSetup.PrintAreas.Add("B2:C5");
        ws.Cell("B4").Value = "kept";

        ws.Row(3).Delete();
        Assert.AreEqual("B2:C3", ws.AutoFilter.Range.RangeAddress.ToString());
        Assert.AreEqual("B2:C4", ws.PageSetup.PrintAreas.Single().RangeAddress.ToString());

        foreach (var address in new[] { "B2:C2", "B2:C3", "B2:C4", "B2:C5" })
            Assert.AreEqual(address, ws.Range(address).RangeAddress.ToString());

        ws.Range("B2:C2").Clear();
        Assert.AreEqual("kept", ws.Cell("B3").Value);
    }

    [Test]
    public void New_table_does_not_get_settings_of_unlisted_table_with_the_same_address([Values("B2:C4", "B2:C5")] string unlistedAddress)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertData(new[] { ("A", "B"), ("1", "2"), ("3", "4"), ("5", "6") });
        var unlisted = ws.Range(unlistedAddress).AsTable("Unlisted");
        unlisted.Theme = XLTableTheme.TableStyleDark1;
        ws.Range(unlistedAddress == "B2:C4" ? "B2:C5" : "B2:C4").CreateTable("Data");
        ws.Row(5).Delete();
        ws.Tables.Remove("Data");

        var table = ws.Cell("B2").InsertTable(new[] { new { C = 1, D = 2 }, new { C = 3, D = 4 } }, "New");

        Assert.AreNotSame(unlisted, table);
        Assert.AreNotEqual(XLTableTheme.TableStyleDark1, table.Theme);
    }

    [Test]
    public void Table_can_move_to_the_address_of_a_table_that_no_code_uses()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").InsertData(new[] { ("A", "B"), ("1", "2"), ("3", "4"), ("5", "6") });
        var unused = CreateUnusedTable();
        var table = ws.Range("A1:B3").AsTable();
        GC.Collect();
        Assert.IsFalse(unused.IsAlive);

        table.Resize("A1:B4");

        Assert.AreEqual("A1:B4", table.RangeAddress.ToString());
        Assert.AreSame(table, ws.Range("A1:B4").AsTable());

        // The method is separate, so no local variable keeps the table.
        [MethodImpl(MethodImplOptions.NoInlining)]
        WeakReference CreateUnusedTable() => new(ws.Range("A1:B4").AsTable());
    }

    [Test]
    public void Deleted_table_and_its_range_have_no_valid_address()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("B2").InsertTable(new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } });
        var range = ws.Range("B2:C4");
        var next = ws.Range("B5:C7");

        range.Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.IsFalse(table.RangeAddress.IsValid);
        Assert.IsFalse(range.RangeAddress.IsValid);
        Assert.AreEqual("B2:C4", next.RangeAddress.ToString());
    }

    [TestCase(XLShiftDeletedCells.ShiftCellsUp)]
    [TestCase(XLShiftDeletedCells.ShiftCellsLeft)]
    public void Range_in_the_deleted_area_has_no_valid_address(XLShiftDeletedCells shift)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var inside = ws.Range("F6:G7");
        ws.SelectedRanges.RemoveAll();
        ws.SelectedRanges.Add(ws.Range("F6:F7"));
        ws.Range("G6:G7").Merge();
        ws.Range("F6:G6").AddConditionalFormat().WhenIsTrue("TRUE").Fill.SetBackgroundColor(XLColor.Red);

        ws.Range("E5:H8").Delete(shift);

        Assert.IsFalse(inside.RangeAddress.IsValid);
        Assert.IsEmpty(ws.MergedRanges);
        Assert.IsEmpty(ws.SelectedRanges);
        Assert.IsEmpty(ws.ConditionalFormats);
    }

    [Test]
    public void Filter_of_loaded_table_can_be_applied_again_and_sorted()
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var table = wb.AddWorksheet("Sheet1").Cell("A1").InsertTable(new[] { new { A = "b" }, new { A = "a" }, new { A = "c" } }, "Data");
            table.AutoFilter.Column(1).AddFilter("a").AddFilter("b");
            wb.SaveAs(ms);
        }

        using var loaded = new XLWorkbook(ms);
        var ws = loaded.Worksheet("Sheet1");
        var filter = ws.Table("Data").AutoFilter;
        Assert.IsTrue(ws.Row(4).IsHidden);

        ws.Cell("A4").Value = "a";
        filter.Reapply();
        Assert.IsFalse(ws.Row(4).IsHidden);

        filter.Sort();
        Assert.AreEqual(new[] { "a", "a", "b" }, ws.Range("A2:A4").Cells().Select(cell => cell.GetText()));
    }

    [Test]
    public void Delete_of_table_after_its_totals_row_shows_all_rows()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { new { A = "a" }, new { A = "b" } }, "Data");
        table.ShowTotalsRow = true;
        table.AutoFilter.Column(1).EqualTo("a");
        Assert.IsTrue(ws.Row(3).IsHidden);

        ws.Row(4).Delete();
        ws.Column(1).Delete();

        Assert.IsEmpty(ws.Tables);
        Assert.IsFalse(ws.Row(3).IsHidden);
    }

    [Test]
    public void Merged_range_does_not_change_with_the_data_range_of_a_table([Values] bool isDataRangeMerged)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) });
        var dataRange = table.DataRange!;
        (isDataRangeMerged ? dataRange : ws.Range("A2:B3")).Merge();
        ws.Range("A2:B3").Select();

        dataRange.InsertColumnsAfter(1);
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("A3:B4", ws.MergedRanges.Single().RangeAddress.ToString());
        Assert.AreEqual("A3:B4", ws.SelectedRanges.Single().RangeAddress.ToString());
    }

    [Test]
    public void Totals_row_that_is_the_last_row_of_a_table_removes_the_table()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) });
        table.ShowTotalsRow = true;
        for (var i = 0; i < 3; ++i)
            ws.Row(1).Delete();

        Assert.AreEqual("A1:B1", table.RangeAddress.ToString());

        table.ShowTotalsRow = false;

        Assert.IsEmpty(ws.Tables);
        SaveAndLoad(wb, loaded => Assert.IsEmpty(loaded.Tables));
    }

    [TestCase("4:6", "B3:C3")]
    [TestCase("5:9", "B3:C4")]
    [TestCase("1:3", "B1:C2")]
    [TestCase("4:4", "B3:C4")]
    public void Delete_that_ends_after_a_range_keeps_the_other_rows(string deleted, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Range("B3:C5").SetAutoFilter();
        ws.Range("B3:C5").Merge();
        ws.PageSetup.PrintAreas.Add("B3:C5");
        ws.Range("F3:G5").Merge();

        ws.Range(deleted).Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual(expected.Replace('B', 'F').Replace('C', 'G'), ws.MergedRanges.Last().RangeAddress.ToString());
        AssertAreas(ws);
        SaveAndLoad(wb, AssertAreas);

        void AssertAreas(IXLWorksheet sheet)
        {
            Assert.AreEqual(expected, sheet.AutoFilter.Range!.RangeAddress.ToStringRelative());
            Assert.AreEqual(expected, sheet.PageSetup.PrintAreas.Single().RangeAddress.ToStringRelative());
            Assert.AreEqual(expected, sheet.MergedRanges.First().RangeAddress.ToStringRelative());
        }
    }

    [TestCase("D:F", "C2:C4")]
    [TestCase("E:H", "C2:D4")]
    [TestCase("A:C", "A2:B4")]
    public void Delete_that_ends_after_a_range_keeps_the_other_columns(string deleted, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Range("C2:E4").Merge();
        ws.PageSetup.PrintAreas.Add("C2:E4");

        ws.Range(deleted).Delete(XLShiftDeletedCells.ShiftCellsLeft);

        AssertAreas(ws);
        SaveAndLoad(wb, AssertAreas);

        void AssertAreas(IXLWorksheet sheet)
        {
            Assert.AreEqual(expected, sheet.PageSetup.PrintAreas.Single().RangeAddress.ToStringRelative());
            Assert.AreEqual(expected, sheet.MergedRanges.Single().RangeAddress.ToStringRelative());
        }
    }

    [Test]
    public void Merged_range_does_not_change_with_a_different_range_of_the_same_address([Values(0, 25)] int otherRanges)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        for (var i = 0; i < otherRanges; i++)
            ws.Range(1, 5 + 2 * i, 1, 6 + 2 * i).Merge();

        ws.Range("A2:B3").Merge();
        var range = ws.Range("A2:B4");
        ws.Row(4).Delete();
        range.InsertRowsBelow(1);

        Assert.AreEqual("A2:B4", range.RangeAddress.ToString());
        Assert.AreEqual("A2:B3", ws.MergedRanges.Last().RangeAddress.ToString());

        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("A3:B4", ws.MergedRanges.Last().RangeAddress.ToString());
        Assert.AreEqual(otherRanges + 1, ws.MergedRanges.Count());
    }

    [TestCase("5:7", "B3:C4")]
    [TestCase("4:6", "B3:C3")]
    public void Delete_that_ends_after_a_table_keeps_the_table(string deleted, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("B3").InsertTable(new[] { (1, 2), (3, 4) });

        ws.Range(deleted).Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual(expected, table.RangeAddress.ToString());
        Assert.AreSame(table, ws.Tables.Single());
    }

    [Test]
    public void Deleted_full_columns_and_rows_have_no_valid_address()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var columns = ws.Range("A:B");
        var otherColumns = ws.Range("D:E");
        columns.Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.IsFalse(columns.RangeAddress.IsValid);
        Assert.AreEqual("D:E", otherColumns.RangeAddress.ToString());

        var rows = ws.Range("1:2");
        var otherRows = ws.Range("4:5");
        rows.Delete(XLShiftDeletedCells.ShiftCellsLeft);

        Assert.IsFalse(rows.RangeAddress.IsValid);
        Assert.AreEqual("4:5", otherRows.RangeAddress.ToString());
    }

    [Test]
    public void Picture_corner_that_moves_to_the_deleted_cell_still_moves()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var picture = AddPicture(ws).MoveTo(ws.Cell("B2"), 1, 2, ws.Cell("D5"), 3, 4);

        ws.Range("B2").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("B3", picture.TopLeftCell!.Address.ToString());
        Assert.AreEqual("D6", picture.BottomRightCell!.Address.ToString());
    }

    [Test]
    public void New_filter_after_delete_of_sorted_filter_has_no_sort()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertData(new[] { ("A", "B", "C"), ("1", "2", "3") });
        ws.Range("B2:D3").SetAutoFilter().Sort(3);

        ws.Range("B2:D3").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Range("F1:G3").SetAutoFilter();

        SaveAndLoad(wb, loaded => Assert.IsFalse(loaded.AutoFilter.Sorted));
    }

    [TestCaseSource(nameof(Deletes))]
    public void Delete_of_all_cells_of_filter_removes_filter(Action<IXLWorksheet> delete)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb);

        delete(ws);

        Assert.IsFalse(ws.AutoFilter.IsEnabled);
        Assert.IsNull(ws.AutoFilter.Range);
        Assert.IsFalse(ws.Row(2).IsHidden || ws.Row(3).IsHidden || ws.Row(4).IsHidden);
        SaveAndLoad(wb, loaded => Assert.IsFalse(loaded.AutoFilter.IsEnabled));

        // A new filter does not have the conditions of the removed filter.
        ws.Range("F1:G3").SetAutoFilter().Reapply();
        Assert.IsFalse(ws.Row(2).IsHidden || ws.Row(3).IsHidden);
    }

    [Test]
    public void Delete_of_some_cells_of_filter_keeps_filter()
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb);

        ws.Row(4).Delete();

        Assert.IsTrue(ws.AutoFilter.IsEnabled);
        Assert.AreEqual("B2:C3", ws.AutoFilter.Range!.RangeAddress.ToString());
        SaveAndLoad(wb, loaded => Assert.IsTrue(loaded.AutoFilter.IsEnabled));
    }

    private static IXLWorksheet AddFilter(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertData(new[] { ("Name", "Value"), ("a", "1"), ("b", "2") });
        ws.Range("B2:C4").SetAutoFilter().Column(1).EqualTo("a");
        Assert.IsTrue(ws.Row(4).IsHidden);
        return ws;
    }

    [TestCase("4:6", "C4", 5, 0)]
    [TestCase("5:5", "C5", 5, 0)]
    [TestCase("B:C", "B5", 0, 7)]
    [TestCase("C:C", "C5", 0, 7)]
    [TestCase("1:2", "C3", 5, 7)]
    public void Delete_of_anchor_cell_moves_picture_to_next_cell(string deleted, string expectedCell, int left, int top)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var picture = AddPicture(ws).MoveTo(ws.Cell("C5"), 5, 7);

        Delete(ws, deleted);

        Assert.AreEqual(expectedCell, picture.TopLeftCell!.Address.ToString());
        Assert.AreEqual(new System.Drawing.Point(left, top), picture.GetOffset(XLMarkerPosition.TopLeft));
        SaveAndLoad(wb, loaded => Assert.AreEqual(expectedCell, loaded.Pictures.Single().TopLeftCell!.Address.ToString()));
    }

    [TestCase("6:9", "C5", "D6")]
    [TestCase("4:9", "C4", "D4")]
    [TestCase("D:F", "C5", "D8")]
    public void Delete_of_anchor_cells_changes_size_of_picture(string deleted, string expectedFirst, string expectedLast)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var picture = AddPicture(ws).MoveTo(ws.Cell("C5"), ws.Cell("D8"));

        Delete(ws, deleted);

        Assert.AreEqual(expectedFirst, picture.TopLeftCell!.Address.ToString());
        Assert.AreEqual(expectedLast, picture.BottomRightCell!.Address.ToString());
        SaveAndLoad(wb, loaded => Assert.AreEqual(expectedLast, loaded.Pictures.Single().BottomRightCell!.Address.ToString()));
    }

    [TestCase("1:1")]
    [TestCase("A:A")]
    public void Delete_does_not_move_free_floating_picture(string deleted)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var picture = AddPicture(ws).MoveTo(100, 200);

        Delete(ws, deleted);

        Assert.AreEqual((100, 200), (picture.Left, picture.Top));
        SaveAndLoad(wb, loaded => Assert.AreEqual((100, 200), (loaded.Pictures.Single().Left, loaded.Pictures.Single().Top)));
    }

    [Test]
    public void Delete_with_picture_after_the_last_row_does_not_throw()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        AddPicture(ws).MoveTo(ws.Cell(XLHelper.MaxRowNumber, 3));
        ws.Row(1).InsertRowsAbove(1);

        Assert.DoesNotThrow(() => ws.Row(5).Delete());
    }

    private static IXLPicture AddPicture(IXLWorksheet ws)
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\ImageHandling.png"));
        return ws.AddPicture(stream, XLPictureFormat.Png, "Image");
    }

    [TestCase("2:8", "1", "1")]
    [TestCase("1:8", "1", "")]
    [TestCase("5:6", "1,5,6,9", "1,4,7")]
    [TestCase("5:5", "1,5,6,9", "1,4,5,8")]
    [TestCase("1:3", "2,1048576", "1048573")]
    public void Delete_of_rows_or_columns_keeps_page_breaks_valid(string deletedRows, string breaks, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        foreach (var pageBreak in ToNumbers(breaks))
            ws.PageSetup.AddHorizontalPageBreak(pageBreak);

        Delete(ws, deletedRows);

        CollectionAssert.AreEqual(ToNumbers(expected), ws.PageSetup.RowBreaks);
        SaveAndLoad(wb, loaded => CollectionAssert.AreEqual(ToNumbers(expected), loaded.PageSetup.RowBreaks));
    }

    [Test]
    public void Delete_of_columns_joins_page_breaks()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.AddVerticalPageBreak(3);
        ws.PageSetup.AddVerticalPageBreak(4);
        ws.PageSetup.AddVerticalPageBreak(9);

        ws.Columns("C:D").Delete();

        CollectionAssert.AreEqual(new[] { 2, 7 }, ws.PageSetup.ColumnBreaks);
    }

    [Test]
    public void Shift_of_some_cells_does_not_move_page_breaks()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.AddHorizontalPageBreak(5);
        ws.PageSetup.AddVerticalPageBreak(5);

        ws.Range("A1").InsertRowsAbove(1);
        ws.Range("A1").InsertColumnsBefore(1);
        ws.Range("B2").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Range("B2").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        CollectionAssert.AreEqual(new[] { 5 }, ws.PageSetup.RowBreaks);
        CollectionAssert.AreEqual(new[] { 5 }, ws.PageSetup.ColumnBreaks);
    }

    [Test]
    public void Insert_removes_page_breaks_after_the_last_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.PageSetup.AddHorizontalPageBreak(5);
        ws.PageSetup.AddHorizontalPageBreak(XLHelper.MaxRowNumber);

        ws.Row(1).InsertRowsAbove(1);

        CollectionAssert.AreEqual(new[] { 6 }, ws.PageSetup.RowBreaks);
    }

    [Test]
    [Issue("193")]
    public void Delete_of_all_rows_or_columns_removes_the_content_of_the_sheet([Values] bool rows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb);
        ws.Cell("F2").InsertTable(new[] { new { A = 1, B = 2 } }, "Data");
        ws.PageSetup.PrintAreas.Add("B2:C4");
        ws.PageSetup.AddHorizontalPageBreak(5);
        ws.PageSetup.AddVerticalPageBreak(5);
        ws.PageSetup.SetRowsToRepeatAtTop(1, 2);
        ws.PageSetup.SetColumnsToRepeatAtLeft(1, 2);
        ws.Range("H1:I2").Merge().Select();
        ws.Range("B2:C4").AddConditionalFormat().WhenIsTrue("TRUE").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("B2:C4").CreateDataValidation().WholeNumber.GreaterThan(1);
        ws.SparklineGroups.Add("K1", "B2:C2");
        ws.Cell("K2").CreateComment().AddText("Text");
        ws.Cell("K3").SetHyperlink(new XLHyperlink("https://example.com"));
        var picture = AddPicture(ws).MoveTo(ws.Cell("C5"));
        var range = ws.Range("B2:C4");

        if (rows)
            ws.Rows().Delete();
        else
            ws.Columns().Delete();

        AssertSheet(ws);
        Assert.IsEmpty(ws.SelectedRanges);
        Assert.IsFalse(range.RangeAddress.IsValid);
        Assert.IsFalse(ws.Row(4).IsHidden);
        Assert.AreEqual(rows ? "C1" : "A5", picture.TopLeftCell.Address.ToString());
        SaveAndLoad(wb, AssertSheet);

        void AssertSheet(IXLWorksheet sheet)
        {
            Assert.IsEmpty(sheet.CellsUsed(XLCellsUsedOptions.All));
            Assert.IsEmpty(sheet.Tables);
            Assert.IsFalse(sheet.AutoFilter.IsEnabled);
            Assert.IsEmpty(sheet.PageSetup.PrintAreas);
            Assert.IsEmpty(sheet.MergedRanges);
            Assert.IsEmpty(sheet.ConditionalFormats);
            Assert.IsEmpty(sheet.DataValidations);
            Assert.IsEmpty(sheet.SparklineGroups);
            Assert.IsEmpty(sheet.Hyperlinks);

            // The lines in the other direction stay.
            CollectionAssert.AreEqual(rows ? [] : new[] { 5 }, sheet.PageSetup.RowBreaks);
            CollectionAssert.AreEqual(rows ? new[] { 5 } : [], sheet.PageSetup.ColumnBreaks);
            Assert.AreEqual(rows ? 0 : 2, sheet.PageSetup.LastRowToRepeatAtTop);
            Assert.AreEqual(rows ? 2 : 0, sheet.PageSetup.LastColumnToRepeatAtLeft);
        }
    }

    [Test]
    [Issue("193")]
    public void Delete_of_all_rows_or_columns_keeps_the_content_of_other_sheets([Values] bool rows)
    {
        using var wb = new XLWorkbook();
        var ws = AddFilter(wb);
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").InsertTable(new[] { new { A = 1, B = 2 } }, "Data");
        other.Cell("D1").FormulaA1 = "Sheet1!B2";
        other.Range("A1:B2").AddConditionalFormat().WhenIsTrue("Sheet1!$B$2=1").Fill.SetBackgroundColor(XLColor.Red);
        wb.DefinedNames.Add("Name", "Sheet1!$B$2");

        if (rows)
            ws.Rows().Delete();
        else
            ws.Columns().Delete();

        Assert.AreEqual("A1:B2", other.Tables.Single().RangeAddress.ToString());
        Assert.AreEqual("Sheet1!B2", other.Cell("D1").FormulaA1);
        Assert.AreEqual("Sheet1!$B$2=1", other.ConditionalFormats.Single().Values.Single().Value.Value);
        Assert.AreEqual("Sheet1!$B$2", wb.DefinedName("Name").RefersTo);
    }

    [Test]
    [Issue("193")]
    public void Delete_of_all_rows_or_columns_removes_the_rules_of_each_area([Values] bool rows, [Values("A:A", "1:1", "A1:XFD1048576", "B2:C4,A:A")] string areas)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var ranges = ws.Ranges(areas).ToList();
        var validation = ranges[0].CreateDataValidation();
        validation.WholeNumber.GreaterThan(1);
        foreach (var range in ranges)
        {
            range.AddConditionalFormat().WhenIsTrue("A1>5").Fill.SetBackgroundColor(XLColor.Red);
            validation.AddRange(range);
        }

        if (rows)
            ws.Rows().Delete();
        else
            ws.Columns().Delete();

        Assert.IsEmpty(ws.ConditionalFormats);
        Assert.IsEmpty(ws.DataValidations);
    }

    [Test]
    [Issue("193")]
    public void Delete_of_all_rows_or_columns_keeps_the_dates_of_sparklines_in_other_sheets([Values] bool rows)
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        var ws = wb.AddWorksheet("Sheet1");
        ws.SparklineGroups.Add("A1", "Data!B1:F1").SetDateRange(data.Range("B2:F2"));

        if (rows)
            data.Rows().Delete();
        else
            data.Columns().Delete();

        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var loaded = new XLWorkbook(ms);
        foreach (var workbook in new[] { wb, loaded })
        {
            var group = workbook.Worksheet("Sheet1").SparklineGroups.Single();
            Assert.AreEqual("Data!B2:F2", group.DateRange!.RangeAddress.ToString(XLReferenceStyle.A1, true));
            Assert.AreEqual("B1:F1", group.Single().SourceData.RangeAddress.ToString());
        }
    }

    [Test]
    [Issue("193")]
    public void Sheet_without_cells_can_get_new_content([Values] bool rows)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertTable(new[] { new { A = 1, B = 2 } }, "Data");
        if (rows)
            ws.Rows().Delete();
        else
            ws.Columns().Delete();

        ws.Cell("B2").InsertTable(new[] { new { C = 1, D = 2 }, new { C = 3, D = 4 } }, "Data");
        ws.Row(1).InsertRowsAbove(1);

        SaveAndLoad(wb, loaded =>
        {
            Assert.AreEqual("B3:C5", loaded.Tables.Single().RangeAddress.ToString());
            CollectionAssert.AreEqual(new[] { "C", "D" }, loaded.Tables.Single().Fields.Select(field => field.Name));
        });
    }

    private static int[] ToNumbers(string text)
    {
        return text.Split(',', StringSplitOptions.RemoveEmptyEntries).Select(int.Parse).ToArray();
    }

    private static void Delete(IXLWorksheet ws, string address)
    {
        var range = ws.Range(address);
        range.Delete(range.RowCount() == XLHelper.MaxRowNumber
            ? XLShiftDeletedCells.ShiftCellsLeft
            : XLShiftDeletedCells.ShiftCellsUp);
    }

    private static readonly TestCaseData[] DeletesOfTotalsRow = new (string Name, Action<IXLWorksheet> Delete, string Table, string Data, bool ShowTotalsRow)[]
    {
        ("sheet row", ws => ws.Row(5).Delete(), "B2:C4", "B3:C4", false),
        ("totals row of the table", ws => ws.Table("T").TotalsRow().Delete(), "B2:C4", "B3:C4", false),
        ("cells of the row and other cells", ws => ws.Range("A5:D6").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:C4", "B3:C4", false),
        ("totals row and a data row", ws => ws.Rows(4, 5).Delete(), "B2:C3", "B3:C3", false),
        ("some cells of the row", ws => ws.Range("B5").Delete(XLShiftDeletedCells.ShiftCellsUp), "B2:C5", "B3:C4", true),
        ("cells move to the left", ws => ws.Range("B5:C5").Delete(XLShiftDeletedCells.ShiftCellsLeft), "B2:C5", "B3:C4", true),
        ("data row", ws => ws.Row(4).Delete(), "B2:C4", "B3:C3", true),
        ("row below the table", ws => ws.Row(6).Delete(), "B2:C5", "B3:C4", true)
    }.Select(x => new TestCaseData(x.Delete, x.Table, x.Data, x.ShowTotalsRow).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(DeletesOfTotalsRow))]
    [Issue("209")]
    public void Table_without_its_totals_row_keeps_all_data_rows(Action<IXLWorksheet> delete, string expectedTable, string expectedData, bool showTotalsRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("B2").InsertTable(new[] { (1, 2), (3, 4) }, "T");
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;

        delete(ws);

        AssertTable(table);
        SaveAndLoad(wb, loaded => AssertTable(loaded.Table("T")));

        // The next change of the property must not remove a data row.
        table.ShowTotalsRow = false;
        Assert.AreEqual(expectedData, table.DataRange.RangeAddress.ToString());

        void AssertTable(IXLTable table)
        {
            Assert.AreEqual(expectedTable, table.RangeAddress.ToString());
            Assert.AreEqual(expectedData, table.DataRange.RangeAddress.ToString());
            Assert.AreEqual(showTotalsRow, table.ShowTotalsRow);
            Assert.AreEqual(showTotalsRow ? expectedData.Replace("B3", "B2") : expectedTable, table.AutoFilter.Range.RangeAddress.ToString());
        }
    }

    [Test]
    [Issue("209")]
    public void New_totals_row_after_a_delete_has_the_old_content([Values] bool isDeletedWithDataRow, [Values] bool isSavedWithoutTotalsRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("F9").Value = 5;
        var table = ws.Cell("B2").InsertTable(new[] { (1, 2, 3), (4, 5, 6), (7, 8, 9) }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowLabel = "Total";
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field(2).TotalsRowFormulaA1 = "SUM(D3)+F9";

        ws.Rows(isDeletedWithDataRow ? 5 : 6, 6).Delete();
        if (isSavedWithoutTotalsRow)
        {
            using var stream = new MemoryStream();
            wb.SaveAs(stream, validate: true);
        }

        Assert.IsFalse(table.ShowTotalsRow);
        table.ShowTotalsRow = true;

        AssertTotalsRow(table);
        SaveAndLoad(wb, loaded => AssertTotalsRow(loaded.Table("T")));

        void AssertTotalsRow(IXLTable shownTable)
        {
            // The delete moves the cell F9. The new totals row moves only the cells of the table.
            var row = isDeletedWithDataRow ? 5 : 6;
            Assert.AreEqual(row, shownTable.TotalsRow().RowNumber());
            Assert.AreEqual("Total", shownTable.Field(0).TotalsRowLabel);
            Assert.AreEqual("Total", shownTable.Worksheet.Cell(row, 2).Value);
            Assert.AreEqual(isDeletedWithDataRow ? 7 : 15, shownTable.Worksheet.Cell(row, 3).Value);
            Assert.AreEqual($"SUM(D3)+F{(isDeletedWithDataRow ? 7 : 8)}", shownTable.Field(2).TotalsRowFormulaA1);
            Assert.AreEqual(8, shownTable.Worksheet.Cell(row, 4).Value);
        }
    }

    [Test]
    [Issue("209")]
    public void New_totals_row_after_a_delete_is_below_the_data()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) }, "T");
        table.ShowTotalsRow = true;
        ws.Row(4).Delete();

        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;

        Assert.AreEqual("A2:B3", table.DataRange.RangeAddress.ToString());
        Assert.AreEqual(6, ws.Cell("B4").Value);
    }

    private static readonly TestCaseData[] DeletesAfterHeaderRow = new (string Name, Action<IXLWorksheet> Delete, int[] Expected)[]
    {
        ("all rows", ws => { ws.Row(1).Delete(); ws.Row(1).Delete(); ws.Row(1).Delete(); }, []),
        ("totals row", ws => ws.Row(3).Delete(), [1, 1, 2, 3]),
        ("cells of the table", ws => ws.Range("A1:B3").Delete(XLShiftDeletedCells.ShiftCellsUp), [])
    }.Select(x => new TestCaseData(x.Delete, x.Expected).SetArgDisplayNames(x.Name)).ToArray();

    [TestCaseSource(nameof(DeletesAfterHeaderRow))]
    [Issue("209")]
    public void Delete_of_the_totals_row_does_not_use_the_names_of_the_header_row(Action<IXLWorksheet> delete, int[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { (1, 1), (2, 3) }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowLabel = "-";
        table.Field(1).TotalsRowFormulaA1 = "SUM(B2:B3)";

        // The first data row is now the header row. Its two cells have the same value.
        ws.Row(1).Delete();

        Assert.DoesNotThrow(() => delete(ws));

        // The header cells still have numbers.
        CollectionAssert.AreEqual(expected.Select(value => (XLCellValue)value), ws.CellsUsed().Select(cell => cell.Value));
        Assert.AreEqual(expected.Length > 0, ws.Tables.Any());
    }

    [Test]
    [Issue("209")]
    public void Delete_of_each_row_removes_a_table_with_equal_labels()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) }, "T");
        table.ShowTotalsRow = true;
        table.Fields.ForEach(field => field.TotalsRowLabel = "-");

        for (var row = 0; row < 4; ++row)
            Assert.DoesNotThrow(() => ws.Row(1).Delete());

        Assert.IsEmpty(ws.Tables);
        Assert.IsEmpty(ws.CellsUsed());
    }

    [Test]
    [Issue("209")]
    public void Delete_of_the_totals_row_keeps_the_formula_of_a_moved_field()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
        table.ShowTotalsRow = true;
        table.Field(2).TotalsRowFormulaA1 = "SUM(C2:C3)";

        // No code reads the fields between the two changes.
        ws.Column(2).Delete();
        ws.Row(4).Delete();
        table.ShowTotalsRow = true;

        Assert.AreEqual("SUM(B2:B3)", ws.Cell("B4").FormulaA1);
        Assert.AreEqual(9, ws.Cell("B4").Value);
    }

    [TestCase("A5:D6", "SUM(A6:B6)", "D5", "SUM(A5:B5)")]
    [TestCase("A5:D6", "SUM(A3:B6)", "D5", "SUM(A3:B5)")]
    [TestCase("A5:D6", "SUM(A6:B8)", "D5", "SUM(A5:B6)")]
    [TestCase("A6:D6", "SUM(A6:B6)", "D6", "SUM(A6:B6)")]
    [TestCase("B5:D6", "SUM(A6:B6)", "D5", "SUM(A6:B6)")]
    [Issue("209")]
    public void Formula_with_a_reference_outside_the_table_refers_to_the_new_totals_row(string deletedCells, string formula, string totalsCell, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("B2").InsertTable(new[] { (1, 2, 3), (4, 5, 6), (7, 8, 9) }, "T");
        table.ShowTotalsRow = true;
        table.Field(2).TotalsRowFormulaA1 = formula;

        ws.Range(deletedCells).Delete(XLShiftDeletedCells.ShiftCellsUp);
        table.ShowTotalsRow = true;

        Assert.AreEqual(expected, ws.Cell(totalsCell).FormulaA1);
    }

    [Test]
    [Issue("209")]
    public void Formula_of_a_hidden_totals_row_without_space_in_the_sheet_does_not_stop_a_change_of_the_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Range("B1048573:C1048575").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFormulaA1 = "SUM(A1048576:C1048576)";
        table.ShowTotalsRow = false;

        ws.Row(5).InsertRowsAbove(1);
        ws.Column(5).InsertColumnsBefore(1);
        ws.Row(5).Delete();

        table.ShowTotalsRow = true;
        Assert.AreEqual("SUM(#REF!)", table.Field(1).TotalsRowFormulaA1);
    }

    [TestCase("B1048576*2", "B1048576*2")]
    [TestCase("SUM(B1048574:B1048576)", "SUM(B1048574:B1048576)")]
    [TestCase("SUM(Main!B2:B1048576)", "SUM(Main!B2:B1048576)")]
    [Issue("209")]
    public void Formula_of_a_hidden_totals_row_without_space_in_the_sheet_follows_the_columns(string formula, string expected)
    {
        foreach (var isDeleted in new[] { true, false })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Main");
            var table = ws.Range("B1048573:C1048575").CreateTable("T");
            table.ShowTotalsRow = true;
            table.Field(1).TotalsRowFormulaA1 = formula;
            if (isDeleted)
                ws.Row(1048576).Delete();
            else
                table.ShowTotalsRow = false;

            // The table now ends at the last row of the sheet.
            ws.Row(1048000).InsertRowsAbove(1);
            ws.Column(1).InsertColumnsBefore(1);
            ws.Column(6).InsertColumnsBefore(1);
            ws.Column(1).Delete();
            ws.Row(1048000).Delete();
            table.ShowTotalsRow = true;

            Assert.AreEqual(expected, table.Field(1).TotalsRowFormulaA1);
        }
    }

    [TestCase("Main!A5:E5", 2, "Main!A5:E5")]
    [TestCase("Main!A5:E5", 1, "Main!A4:E4")]
    [TestCase("Main!A4:E5", 2, "Main!A4:E5")]
    [TestCase("Main!A5:E8", 1, "Main!A4:E7")]
    [Issue("209")]
    public void Formula_of_a_table_copy_changes_like_a_cell_if_it_does_not_include_the_deleted_totals_row(string reference, int newRows, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6), (7, 8, 9) }, "T");
        table.ShowTotalsRow = true;
        table.Field(2).TotalsRowFormulaA1 = $"SUM({reference})";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();

        // The totals row of the first table gets a different row than the reference.
        table.ShowTotalsRow = true;
        if (newRows == 2)
            table.AppendData(new[] { (1, 1, 1), (2, 2, 2) });
        else
            table.ReplaceData(new[] { (1, 1, 1) });

        var usualCell = wb.AddWorksheet("Other").Cell("A1");
        usualCell.FormulaA1 = $"SUM({reference})";
        ws.Row(table.TotalsRow().RowNumber()).Delete();
        copy.ShowTotalsRow = true;

        Assert.AreEqual($"SUM({expected})", copy.Field(2).TotalsRowFormulaA1);
        Assert.AreEqual(usualCell.FormulaA1, copy.Field(2).TotalsRowFormulaA1);
    }

    [TestCase("A4:C6", true, 2, "SUM(Main!D4:E4)")]
    [TestCase("A4:C6", false, 2, "SUM(Main!D4:E4)")]
    [TestCase("A3:E6", true, 2, "SUM(#REF!)")]
    [TestCase("A3:E6", false, 2, "SUM(#REF!)")]
    [TestCase("A5:E6", true, 2, "SUM(Main!A4:E4)")]
    [TestCase("A3:E5", true, 0, "SUM(#REF!)")]
    [TestCase("A3:E5", false, 0, "SUM(Main!A3:E3)")]
    [TestCase("A4:E4", false, 0, "SUM(Main!A4:E4)")]
    [Issue("209")]
    public void Formula_of_a_table_copy_loses_deleted_cells_that_are_not_in_the_totals_row(string deletedCells, bool showTotalsRow, int newRows, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
        table.ShowTotalsRow = true;
        table.Field(2).TotalsRowFormulaA1 = "SUM(Main!A4:E4)";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();
        table.ShowTotalsRow = true;
        if (newRows > 0)
            table.AppendData(Enumerable.Repeat((7, 8, 9), newRows));

        table.ShowTotalsRow = showTotalsRow;
        ws.Range(deletedCells).Delete(XLShiftDeletedCells.ShiftCellsUp);
        copy.ShowTotalsRow = true;

        Assert.AreEqual(expected, copy.Field(2).TotalsRowFormulaA1);
    }

    [TestCase("Main!B2:E4", "B4:E4", "SUM(Main!B2:E3)")]
    [TestCase("Main!B2:E4", "B3:E4", "SUM(Main!B2:E2)")]
    [TestCase("Main!B4:E4", "B4:E4", "SUM(Main!B4:E4)")]
    [Issue("209")]
    public void Formula_of_a_table_copy_does_not_follow_the_totals_row_if_the_delete_has_only_some_columns_of_the_table(string reference, string deletedCells, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = $"SUM({reference})";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();
        table.ShowTotalsRow = true;

        ws.Range(deletedCells).Delete(XLShiftDeletedCells.ShiftCellsUp);
        copy.ShowTotalsRow = true;

        Assert.AreEqual(expected, copy.Field(0).TotalsRowFormulaA1);
    }

    [TestCase("Main!A2:B4", "SUM(Main!A2:B3)")]
    [TestCase("Main!A4:B6", "SUM(Main!A4:B5)")]
    [TestCase("Main!A2:B6", "SUM(Main!A2:B5)")]
    [TestCase("Main!A4:B4", "SUM(#REF!)")]
    [Issue("209")]
    public void Formula_of_a_table_copy_has_the_rows_that_stay_without_the_totals_row(string reference, string expected)
    {
        foreach (var isDeleted in new[] { true, false })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Main");
            var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
            table.ShowTotalsRow = true;
            table.Field(2).TotalsRowFormulaA1 = $"SUM({reference})";
            table.ShowTotalsRow = false;
            var copy = ws.CopyTo("Copy").Tables.Single();
            table.ShowTotalsRow = true;
            var usualCell = wb.AddWorksheet("Other").Cell("A1");
            usualCell.FormulaA1 = $"SUM({reference})";

            if (isDeleted)
                ws.Row(4).Delete();
            else
                table.ShowTotalsRow = false;

            copy.ShowTotalsRow = true;

            Assert.AreEqual(expected, copy.Field(2).TotalsRowFormulaA1);
            Assert.AreEqual(expected, usualCell.FormulaA1);
        }
    }

    [TestCase("Main!B2:E4", "SUM(Main!B2:E3)")]
    [TestCase("Main!B2:E6", "SUM(Main!B2:E5)")]
    [TestCase("Main!B4:E6", "SUM(Main!B4:E5)")]
    [TestCase("Main!A4:E4", "SUM(#REF!)")]
    [Issue("209")]
    public void Formula_of_a_table_copy_with_other_columns_changes_like_a_cell_after_the_delete_of_the_totals_row(string reference, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = $"SUM({reference})";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();
        table.ShowTotalsRow = true;
        var usualCell = wb.AddWorksheet("Other").Cell("A1");
        usualCell.FormulaA1 = $"SUM({reference})";

        ws.Row(4).Delete();
        copy.ShowTotalsRow = true;

        Assert.AreEqual(expected, copy.Field(0).TotalsRowFormulaA1);
        Assert.AreEqual(expected, usualCell.FormulaA1);
    }

    [TestCase("SUM(B3:E4)", "SUM(B3:E3)", "SUM(B3:E4)")]
    [TestCase("SUM(B4:E4)", "SUM(B3:E3)", "SUM(B4:E4)")]
    [TestCase("SUM(B2:E6)", "SUM(B2:E4)", "SUM(B2:E6)")]
    [Issue("209")]
    public void Formula_with_other_columns_includes_the_new_totals_row_after_more_changes(string formula, string deletedAgain, string inserted)
    {
        foreach (var (isDelete, expected) in new[] { (true, deletedAgain), (false, inserted) })
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Main");
            var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowFormulaA1 = formula;
            ws.Row(4).Delete();

            if (isDelete)
                ws.Row(3).Delete();
            else
                ws.Row(4).InsertRowsAbove(1);

            ws.Column(1).InsertColumnsBefore(1);
            ws.Column(1).Delete();
            table.ShowTotalsRow = true;

            Assert.AreEqual(expected, table.Field(0).TotalsRowFormulaA1);
        }
    }

    [Test]
    [Issue("209")]
    public void Formula_of_a_table_copy_keeps_the_rows_below_the_table_after_the_delete_of_the_other_columns()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6) }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowFormulaA1 = "SUM(Main!B2:E6)";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();
        table.ShowTotalsRow = true;

        ws.Row(4).Delete();
        ws.Columns(4, 5).Delete();
        ws.Column(7).Delete();
        copy.ShowTotalsRow = true;

        Assert.AreEqual("SUM(Main!B2:C5)", copy.Field(0).TotalsRowFormulaA1);
    }

    [Test]
    [Issue("209")]
    public void Formula_of_a_table_copy_to_cells_below_the_table_changes_like_a_cell_after_a_resize([Values] bool isDeleted)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Main");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2, 3), (4, 5, 6), (7, 8, 9) }, "T");
        table.ShowTotalsRow = true;
        table.Field(2).TotalsRowFormulaA1 = "SUM(Main!A5:E5)";
        table.ShowTotalsRow = false;
        var copy = ws.CopyTo("Copy").Tables.Single();
        table.ShowTotalsRow = true;
        table.ReplaceData(new[] { (1, 1, 1) });
        table.Resize("A1:E3");
        var usualCell = wb.AddWorksheet("Other").Cell("A1");
        usualCell.FormulaA1 = "SUM(Main!A5:E5)";

        if (isDeleted)
            ws.Row(3).Delete();
        else
            table.ShowTotalsRow = false;

        copy.ShowTotalsRow = true;

        Assert.AreEqual("SUM(Main!A4:E4)", copy.Field(2).TotalsRowFormulaA1);
        Assert.AreEqual(usualCell.FormulaA1, copy.Field(2).TotalsRowFormulaA1);
    }

    [Test]
    [Issue("209")]
    public void Delete_of_the_totals_row_of_a_table_without_a_header_row_keeps_the_data_rows_and_the_totals([Values] bool areFieldsRead)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) }, "T");
        table.ShowTotalsRow = true;
        table.Field(0).TotalsRowLabel = "Total";
        table.Field(1).TotalsRowFormulaA1 = "SUM(B2:B3)";
        table.ShowHeaderRow = false;
        ws.Row(1).Delete();
        if (areFieldsRead)
            Assert.AreEqual(2, table.Fields.Count());

        ws.Row(3).Delete();

        Assert.IsFalse(table.ShowTotalsRow);
        Assert.AreEqual("A1:B2", table.DataRange.RangeAddress.ToString());
        table.ShowTotalsRow = true;
        Assert.AreEqual("Total", ws.Cell("A3").Value);
        Assert.AreEqual("SUM(B1:B2)", ws.Cell("B3").FormulaA1);
    }

    [Test]
    [Issue("209")]
    public void Delete_of_one_row_can_remove_the_totals_rows_of_two_tables()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var tables = new[] { "A1", "D1" }.Select(cell => ws.Cell(cell).InsertTable(new[] { (1, 2), (3, 4) })).ToList();
        foreach (var table in tables)
        {
            table.ShowTotalsRow = true;
            table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        }

        ws.Row(4).Delete();

        CollectionAssert.AreEqual(new[] { false, false }, tables.Select(table => table.ShowTotalsRow));
        SaveAndLoad(wb, loaded =>
        {
            CollectionAssert.AreEqual(new[] { "A2:B3", "D2:E3" }, loaded.Tables.Select(table => table.DataRange.RangeAddress.ToString()));
            CollectionAssert.AreEqual(new[] { false, false }, loaded.Tables.Select(table => table.ShowTotalsRow));
        });
    }

    [Test]
    [Issue("209")]
    public void Structured_references_use_the_rows_of_the_table_after_the_delete_of_its_totals_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) }, "T");
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("H1").FormulaA1 = "SUM(T[Item2])";
        ws.Cell("H2").FormulaA1 = "SUM(T[[#Totals],[Item2]])";
        Assert.AreEqual(6, ws.Cell("H1").Value);
        Assert.AreEqual(6, ws.Cell("H2").Value);

        ws.Row(4).Delete();

        Assert.AreEqual(6, ws.Cell("H1").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("H2").Value);
        table.ShowTotalsRow = true;
        Assert.AreEqual(6, ws.Cell("H2").Value);
    }

    [Test]
    [Issue("209")]
    public void Table_can_get_new_rows_after_the_delete_of_its_totals_row([Values] bool isResize)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        var table = ws.Cell("A1").InsertTable(new[] { (1, 2), (3, 4) }, "T");
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Row(4).Delete();

        if (isResize)
        {
            ws.Cell("A4").InsertData(new[] { (5, 6) });
            table.Resize("A1:B4");
        }
        else
        {
            table.AppendData(new[] { (5, 6) });
        }

        Assert.IsFalse(table.ShowTotalsRow);
        Assert.AreEqual("A2:B4", table.DataRange.RangeAddress.ToString());
        table.ShowTotalsRow = true;
        Assert.AreEqual(12, ws.Cell("B5").Value);
    }

    private static void SaveAndLoad(XLWorkbook wb, Action<IXLWorksheet> assert)
    {
        using var stream = new MemoryStream();
        wb.SaveAs(stream, validate: true);
        using var loaded = new XLWorkbook(stream);
        assert(loaded.Worksheet("Sheet1"));
    }
}
