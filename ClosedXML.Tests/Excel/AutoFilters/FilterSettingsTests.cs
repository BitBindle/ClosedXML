using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.AutoFilters;

/// <summary>
/// Tests for the settings of an autofilter that ClosedXML keeps, but does not use.
/// </summary>
[TestFixture]
public class FilterSettingsTests
{
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string TablePart = "xl/tables/table1.xml";
    private const string StylesPart = "xl/styles.xml";
    private const string Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    private const string SortByColor = """<sortState ref="B3:C5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="0" /><sortCondition descending="1" ref="C3:C5" /></sortState>""";

    #region Sort state

    [Test]
    [Issue("248")]
    public void Sort_state_of_the_file_is_kept([Values] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortByColor);
        using var wb = new XLWorkbook(file);
        var filter = GetFilter(wb, place);
        Assert.AreEqual((true, 1, XLSortOrder.Ascending), (filter.Sorted, filter.SortColumn, filter.SortOrder));

        AssertSortState(SortByColor, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Sort_state_of_a_table_without_a_filter_is_kept()
    {
        using var file = CreateSortedFile(SortPlace.Table, SortByColor);
        PackageEditor.Edit(file, TablePart, xml => ReplaceFilter(xml, ""));
        using var wb = new XLWorkbook(file);
        Assert.IsFalse(wb.Worksheet(1).Table("T").ShowAutoFilter);

        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(PackageEditor.ReadElements(saved, TablePart, "autoFilter"));
        Assert.AreEqual(new[] { SortByColor }, PackageEditor.ReadElements(saved, TablePart, "sortState"));
    }

    [Test]
    [Issue("248")]
    public void Sort_state_without_a_condition_is_kept([Values] SortPlace place)
    {
        const string sortState = """<sortState caseSensitive="1" ref="B3:C5" />""";
        using var file = CreateSortedFile(place, sortState);
        using var wb = new XLWorkbook(file);
        Assert.IsFalse(GetFilter(wb, place).Sorted);

        AssertSortState(sortState, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Sort_state_keeps_the_color_with_a_new_format_id([Values] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortByColor);
        using var wb = new XLWorkbook(file);

        // The save writes the formats of the new sheet first.
        var other = wb.AddWorksheet("Other", 1);
        other.Range("A1:A2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
        wb.Worksheet(2).ConditionalFormats.RemoveAll();

        using var saved = PackageEditor.Save(wb);
        var sortState = PackageEditor.ReadElements(saved, place == SortPlace.Sheet ? SheetPart : TablePart, "sortState").DefaultIfEmpty("").Single();
        AssertColor(saved, sortState, XLColor.Blue);
    }

    [TestCase("insert row above", """<sortState ref="B4:C6"><sortCondition sortBy="cellColor" ref="B4:B6" dxfId="0" /><sortCondition descending="1" ref="C4:C6" /></sortState>""", 1)]
    [TestCase("insert row inside", """<sortState ref="B3:C6"><sortCondition sortBy="cellColor" ref="B3:B6" dxfId="0" /><sortCondition descending="1" ref="C3:C6" /></sortState>""", 1)]
    [TestCase("delete row", """<sortState ref="B3:C4"><sortCondition sortBy="cellColor" ref="B3:B4" dxfId="0" /><sortCondition descending="1" ref="C3:C4" /></sortState>""", 1)]
    [TestCase("insert column before", """<sortState ref="C3:D5"><sortCondition sortBy="cellColor" ref="C3:C5" dxfId="0" /><sortCondition descending="1" ref="D3:D5" /></sortState>""", 1)]
    [TestCase("insert column inside", """<sortState ref="B3:D5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="0" /><sortCondition descending="1" ref="D3:D5" /></sortState>""", 1)]
    [TestCase("delete first sorted column", """<sortState ref="B3:B5"><sortCondition descending="1" ref="B3:B5" /></sortState>""", 1)]
    [TestCase("delete second sorted column", """<sortState ref="B3:B5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="0" /></sortState>""", 1)]
    [TestCase("delete column before", """<sortState ref="A3:B5"><sortCondition sortBy="cellColor" ref="A3:A5" dxfId="0" /><sortCondition descending="1" ref="B3:B5" /></sortState>""", 1)]
    [Issue("248")]
    public void References_of_the_sort_state_move_with_the_cells(string change, string expected, int sortColumn)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            using var file = CreateSortedFile(place, SortByColor);
            using var wb = new XLWorkbook(file);
            var ws = wb.Worksheet(1);
            switch (change)
            {
                case "insert row above": ws.Row(1).InsertRowsAbove(1); break;
                case "insert row inside": ws.Row(4).InsertRowsAbove(1); break;
                case "delete row": ws.Row(4).Delete(); break;
                case "insert column before": ws.Column(1).InsertColumnsBefore(1); break;
                case "insert column inside": ws.Column(3).InsertColumnsBefore(1); break;
                case "delete first sorted column": ws.Column(2).Delete(); break;
                case "delete second sorted column": ws.Column(3).Delete(); break;
                case "delete column before": ws.Column(1).Delete(); break;
                default: throw new ArgumentOutOfRangeException(nameof(change));
            }

            var filter = GetFilter(wb, place);
            Assert.AreEqual((true, sortColumn), (filter.Sorted, filter.SortColumn), place.ToString());
            Assert.AreEqual(expected.Contains("cellColor") ? XLSortOrder.Ascending : XLSortOrder.Descending, filter.SortOrder);
            AssertSortState(expected, wb, place);
        }
    }

    [Test]
    [Issue("248")]
    public void Shift_of_a_part_of_the_filter_does_not_move_the_sort_state()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, SortByColor);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        ws.Range("B4:B4").InsertRowsAbove(1);
        ws.Range("B4:B4").InsertColumnsBefore(1);
        ws.Range("E1:E9").InsertColumnsBefore(1);

        AssertSortState(SortByColor, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Delete_of_all_sorted_cells_removes_the_sort_state([Values] bool rows)
    {
        // Only the first column of the filter and the first data row are sorted.
        using var file = CreateSortedFile(SortPlace.Sheet, """<sortState ref="B3:B3"><sortCondition ref="B3:B3" /></sortState>""");
        using var wb = new XLWorkbook(file);
        if (rows)
            wb.Worksheet(1).Row(3).Delete();
        else
            wb.Worksheet(1).Column(2).Delete();

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Delete_of_the_column_of_the_only_condition_removes_the_sort_state()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, """<sortState ref="B3:C5"><sortCondition ref="C3:C5" /></sortState>""");
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(2, wb.Worksheet(1).AutoFilter.SortColumn);

        wb.Worksheet(1).Column(3).Delete();

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Copy_of_a_sheet_has_the_sort_state([Values] SortPlace place, [Values] bool isOtherWorkbook)
    {
        using var file = CreateSortedFile(place, SortByColor);
        using var wb = new XLWorkbook(file);
        using var otherWb = new XLWorkbook();

        // The other workbook has a different format with the same id.
        otherWb.AddWorksheet("Formats").Range("A1:A2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
        var targetWb = isOtherWorkbook ? otherWb : wb;
        wb.Worksheet(1).ConditionalFormats.RemoveAll();
        wb.Worksheet(1).CopyTo(targetWb, "Copy");

        // The copy does not share the references with its source.
        wb.Worksheet(1).Row(1).InsertRowsAbove(1);

        using var saved = PackageEditor.Save(targetWb);
        var part = place == SortPlace.Sheet ? "xl/worksheets/sheet2.xml" : isOtherWorkbook ? TablePart : "xl/tables/table2.xml";
        var sortState = PackageEditor.ReadElements(saved, part, "sortState").DefaultIfEmpty("").Single();
        Assert.AreEqual(SortByColor, Regex.Replace(sortState, "dxfId=\"\\d+\"", "dxfId=\"0\""));
        AssertColor(saved, sortState, XLColor.Blue);
    }

    [TestCase("sort filter", true, 2)]
    [TestCase("sort filter by the same column", true, 1)]
    [TestCase("sort range", false, 0)]
    [TestCase("sort columns of range", false, 0)]
    [Issue("248")]
    public void Sort_replaces_the_sort_state(string change, bool isSorted, int sortColumn)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            using var file = CreateSortedFile(place, SortByColor);
            using var wb = new XLWorkbook(file);
            var ws = wb.Worksheet(1);
            var filter = GetFilter(wb, place);
            switch (change)
            {
                case "sort filter": filter.Sort(2); break;
                case "sort filter by the same column": filter.Sort(1); break;
                case "sort range": ws.Range("B3:C5").Sort(1); break;
                case "sort columns of range": ws.Range("B3:C5").SortLeftToRight(); break;
                default: throw new ArgumentOutOfRangeException(nameof(change));
            }

            Assert.AreEqual(isSorted, filter.Sorted, place.ToString());
            using var saved = PackageEditor.Save(wb);
            var sortStates = PackageEditor.ReadElements(saved, place == SortPlace.Sheet ? SheetPart : TablePart, "sortState");
            Assert.AreEqual(isSorted ? 1 : 0, sortStates.Length);
            if (isSorted)
            {
                var column = sortColumn == 1 ? "B" : "C";
                Assert.AreEqual($"""<sortState ref="B3:C5"><sortCondition ref="{column}2:{column}5" /></sortState>""", sortStates[0]);
            }
        }
    }

    [Test]
    [Issue("248")]
    public void Sort_of_other_cells_keeps_the_sort_state([Values] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Range("F1:F5").Sort();

        AssertSortState(SortByColor, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Range_without_a_sorted_cell_removes_the_sort_state()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Range("B2:C4").SetAutoFilter();

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Larger_range_keeps_the_sort_state()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Range("A2:D9").SetAutoFilter();

        Assert.AreEqual(2, wb.Worksheet(1).AutoFilter.SortColumn);
        AssertSortState(SortByColor, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Smaller_table_removes_the_sort_state([Values(SortPlace.Table, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Table("T").Resize("B2:B5");

        AssertSortState(null, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Removed_filter_does_not_keep_its_settings()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, """<filterColumn colId="1" hiddenButton="1" showButton="0" />""" + SortByColor);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        ws.AutoFilter.Clear();
        ws.Range("B2:C5").SetAutoFilter();

        Assert.IsFalse(ws.AutoFilter.Sorted);
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { """<autoFilter ref="B2:C5" />""" }, PackageEditor.ReadElements(saved, SheetPart, "autoFilter"));
    }

    [TestCase("""<sortState ref="B3:C5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="99" /></sortState>""")]
    [TestCase("""<sortState ref="B3:C5"><sortCondition sortBy="cellColor" ref="B3:B5" dxfId="abc" /></sortState>""")]
    [TestCase("""<sortState ref="B3:C5"><sortCondition ref="abc" /></sortState>""")]
    [TestCase("""<sortState ref="B3:C5"><sortCondition ref="H3:H5" /></sortState>""")]
    [TestCase("""<sortState><sortCondition ref="B3:B5" /></sortState>""")]
    [TestCase("""<sortState ref="B3:C5"><sortCondition /></sortState>""")]
    [TestCase("""<sortState ref="B3:C5"><sortCondition ref="B3:B5" /><sortCondition /></sortState>""")]
    [Issue("248")]
    public void Sort_state_that_is_not_valid_does_not_stop_the_load(string sortState)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            using var file = CreateSortedFile(place, sortState);
            using var wb = new XLWorkbook(file);
            Assert.AreEqual((false, 0), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn), place.ToString());
            AssertSortState(null, wb, place);
        }
    }

    [Test]
    [Issue("248")]
    public void Condition_outside_of_the_filter_after_a_valid_condition_is_kept([Values] SortPlace place)
    {
        const string sortState = """<sortState ref="B3:C5"><sortCondition ref="C3:C5" /><sortCondition ref="H3:H5" /></sortState>""";
        using var file = CreateSortedFile(place, sortState);
        using var wb = new XLWorkbook(file);

        Assert.AreEqual((true, 2), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn));
        AssertSortState(sortState, wb, place);
    }

    [TestCase("$B$3:$B$5", "$B3:C$5", "B3:B5", "B3:C5")]
    [TestCase("B5:B3", "C5:B3", "B3:B5", "B3:C5")]
    [TestCase("b3:b5", "b3:c5", "B3:B5", "B3:C5")]
    [TestCase("B:B", "B:C", "B1:B1048576", "B1:C1048576")]
    [Issue("248")]
    public void References_of_other_programs_are_saved_in_the_format_of_Excel(string condition, string sorted, string expectedCondition, string expectedSorted)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            using var file = CreateSortedFile(place, $"""<sortState ref="{sorted}"><sortCondition ref="{condition}" /></sortState>""");
            using var wb = new XLWorkbook(file);
            Assert.AreEqual((true, 1), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn), place.ToString());

            AssertSortState($"""<sortState ref="{expectedSorted}"><sortCondition ref="{expectedCondition}" /></sortState>""", wb, place);
        }
    }

    private const string SortBelowHeader = """<sortState ref="A2:C10"><sortCondition ref="A1" /></sortState>""";
    private const string SortWithMoreRows = """<sortState ref="A2:C12"><sortCondition ref="B2:B12" /></sortState>""";
    private const string SortWithMoreColumns = """<sortState ref="A2:D10"><sortCondition ref="B2:B10" /></sortState>""";

    /// <summary>
    /// Valid sort states with cells that the filter does not have. A table has at least one row below its header row.
    /// </summary>
    private static IEnumerable<TestCaseData> SortsOutsideOfFilter
    {
        get
        {
            yield return new TestCaseData(SortPlace.Sheet, "A1:C1", SortBelowHeader, 1);
            foreach (var place in Enum.GetValues<SortPlace>())
            {
                yield return new TestCaseData(place, "A1:C10", SortWithMoreRows, 2);
                yield return new TestCaseData(place, "A1:C10", SortWithMoreColumns, 2);
            }
        }
    }

    [TestCaseSource(nameof(SortsOutsideOfFilter))]
    [Issue("248")]
    public void Save_and_copy_keep_a_sort_state_with_cells_outside_of_the_filter(SortPlace place, string range, string sortState, int sortColumn)
    {
        using var file = CreateSortedFile(place, sortState, range: range);
        using var wb = new XLWorkbook(file);
        AssertSort(wb);

        AssertSortState(sortState, wb, place);
        AssertSort(wb);
        AssertSortState(sortState, wb, place);

        // The source and the target of a copy have the sort state.
        using var target = new XLWorkbook();
        wb.Worksheet(1).CopyTo(target, "Copy");
        AssertSort(wb);
        AssertSort(target);
        AssertSortState(sortState, target, place);
        AssertSortState(sortState, wb, place);

        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        AssertSort(loaded);

        void AssertSort(XLWorkbook workbook)
        {
            var filter = GetFilter(workbook, place);
            Assert.AreEqual((true, sortColumn, XLSortOrder.Ascending), (filter.Sorted, filter.SortColumn, filter.SortOrder));
        }
    }

    [TestCaseSource(nameof(SortsOutsideOfFilter))]
    [Issue("248")]
    public void Insert_before_the_filter_moves_a_sort_state_with_cells_outside_of_the_filter(SortPlace place, string range, string sortState, int sortColumn)
    {
        using var file = CreateSortedFile(place, sortState, range: range);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Row(1).InsertRowsAbove(1);
        wb.Worksheet(1).Column(1).InsertColumnsBefore(1);

        var filter = GetFilter(wb, place);
        Assert.AreEqual((true, sortColumn), (filter.Sorted, filter.SortColumn));
        var expected = Regex.Replace(sortState, "([A-D])(\\d+)", static m => $"{(char)(m.Groups[1].Value[0] + 1)}{int.Parse(m.Groups[2].Value) + 1}");
        AssertSortState(expected, wb, place);
    }

    [TestCase("A1:C1", SortBelowHeader, "A1:C1", true)]
    [TestCase("A1:C1", SortBelowHeader, "A1:C9", true)]
    [TestCase("A1:C1", SortBelowHeader, "A1:B1", false)]
    [TestCase("A1:C1", SortBelowHeader, "A5:C5", false)]
    [TestCase("A1:C10", SortWithMoreRows, "A1:C10", true)]
    [TestCase("A1:C10", SortWithMoreRows, "A1:D11", true)]
    [TestCase("A1:C10", SortWithMoreRows, "A1:C9", false)]
    [TestCase("A1:C10", SortWithMoreRows, "A1:B12", false)]
    [TestCase("A1:C10", SortWithMoreColumns, "A1:C11", true)]
    [Issue("248")]
    public void Different_range_removes_the_sort_state_if_the_filter_loses_a_sorted_cell(string oldRange, string sortState, string newRange, bool isKept)
    {
        var places = oldRange == "A1:C1" ? [SortPlace.Sheet] : Enum.GetValues<SortPlace>();
        foreach (var place in places)
        {
            using var file = CreateSortedFile(place, sortState, range: oldRange);
            using var wb = new XLWorkbook(file);

            ChangeRange(wb, place, newRange);

            Assert.AreEqual(isKept, GetFilter(wb, place).Sorted, place.ToString());
            AssertSortState(isKept ? sortState : null, wb, place);
        }
    }

    [Test]
    [Issue("248")]
    public void Delete_of_rows_removes_the_sort_state_if_the_filter_loses_all_sorted_cells()
    {
        const SortPlace place = SortPlace.Sheet;
        using var file = CreateSortedFile(place, SortWithMoreRows, range: "A1:C10");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Rows(3, 11).Delete();
        AssertSortState("""<sortState ref="A2:C3"><sortCondition ref="B2:B3" /></sortState>""", wb, place);

        wb.Worksheet(1).Row(2).Delete();
        Assert.IsFalse(GetFilter(wb, place).Sorted);
        AssertSortState(null, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Insert_that_moves_only_the_cells_of_the_filter_keeps_only_their_references([Values] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortWithMoreRows, range: "A1:C10");
        using var wb = new XLWorkbook(file);

        // The rows 11 and 12 of the sorted cells do not move.
        wb.Worksheet(1).Range("A1:A10").InsertColumnsBefore(1);

        Assert.AreEqual((true, 2), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn));
        AssertSortState("""<sortState ref="B2:D10"><sortCondition ref="C2:C10" /></sortState>""", wb, place);
    }

    [TestCase("""<sortCondition ref="B2:B12" />""", null, 0)]
    [TestCase("""<sortCondition ref="B1:B12" />""", null, 0)]
    [TestCase("""<sortCondition ref="B2:B12" /><sortCondition ref="C2:C12" />""", """<sortCondition ref="B2:B10" />""", 2)]
    [TestCase("""<sortCondition ref="A2:A12" /><sortCondition ref="B2:B12" />""", """<sortCondition ref="A2:A12" />""", 1)]
    [Issue("248")]
    public void Delete_of_only_the_filter_cells_of_a_column_removes_its_condition(string conditions, string expectedConditions, int sortColumn)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            using var file = CreateSortedFile(place, $"""<sortState ref="A2:C12">{conditions}</sortState>""", range: "A1:C10");
            using var wb = new XLWorkbook(file);

            // The rows 11 and 12 of the sorted cells do not move.
            if (place == SortPlace.Sheet)
                wb.Worksheet(1).Range("B1:B10").Delete(XLShiftDeletedCells.ShiftCellsLeft);
            else
                wb.Worksheet(1).Table("T").Field(1).Delete();

            Assert.AreEqual(expectedConditions is not null, GetFilter(wb, place).Sorted, place.ToString());
            if (expectedConditions is not null)
                Assert.AreEqual(sortColumn, GetFilter(wb, place).SortColumn, place.ToString());

            AssertSortState(expectedConditions is null ? null : $"""<sortState ref="A2:B10">{expectedConditions}</sortState>""", wb, place);
        }
    }

    [TestCase("A2:D10", "A5:C5", true, "A2:C9", "B2:B9")]
    [TestCase("A2:D12", "A5:C5", true, "A2:C9", "B2:B11")]
    [TestCase("A2:C12", "A5:C5", true, "A2:C11", "B2:B11")]
    [TestCase("A2:C12", "A1:A10", false, "A2:B10", "A2:A10")]
    [TestCase("A2:C12", "C1:C10", false, "A2:B10", "B2:B12")]
    [Issue("248")]
    public void Delete_that_moves_only_the_cells_of_the_filter_keeps_only_their_references(string sorted, string deleted, bool rows, string expectedSorted, string expectedCondition)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            var condition = sorted.EndsWith("12") ? "B2:B12" : "B2:B10";
            using var file = CreateSortedFile(place, $"""<sortState ref="{sorted}"><sortCondition ref="{condition}" /></sortState>""", range: "A1:C10");
            using var wb = new XLWorkbook(file);

            wb.Worksheet(1).Range(deleted).Delete(rows ? XLShiftDeletedCells.ShiftCellsUp : XLShiftDeletedCells.ShiftCellsLeft);

            Assert.AreEqual((true, expectedCondition[0] - 'A' + 1), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn), place.ToString());
            AssertSortState($"""<sortState ref="{expectedSorted}"><sortCondition ref="{expectedCondition}" /></sortState>""", wb, place);
        }
    }

    [Test]
    [Issue("248")]
    public void Delete_of_all_data_rows_removes_a_sort_state_with_the_header_row()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, """<sortState ref="A1:C10"><sortCondition ref="B1:B10" /></sortState>""", range: "A1:C10");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Rows(2, 10).Delete();

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [TestCase("A2:C10", "", "B1:B1", false)]
    [TestCase("A2:D10", "", "A1:C1", true)]
    [TestCase("A2:D10", """<sortCondition ref="D2:D10" />""", "B1:B1", false)]
    [Issue("248")]
    public void Change_of_only_the_header_row_removes_the_sort_state_of_the_cells_below(string sorted, string otherCondition, string changed, bool rows)
    {
        using var file = CreateSortedFile(SortPlace.Sheet, $"""<sortState ref="{sorted}"><sortCondition ref="B2:B10" />{otherCondition}</sortState>""", range: "A1:C1");
        using var wb = new XLWorkbook(file);

        if (rows)
            wb.Worksheet(1).Range(changed).InsertRowsAbove(1);
        else
            wb.Worksheet(1).Range(changed).Delete(XLShiftDeletedCells.ShiftCellsLeft);

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Insert_into_the_header_row_removes_the_sort_state_if_the_filter_loses_the_sorted_column()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, """<sortState ref="A2:C10"><sortCondition ref="A2:A10" /></sortState>""", range: "A1:C1");
        using var wb = new XLWorkbook(file);

        // The insert moves the filter to B1:D1, but the sorted cells do not move.
        wb.Worksheet(1).Cell("A1").InsertCellsBefore(1);

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Table_with_a_totals_row_keeps_a_sort_state_with_more_rows([Values(SortPlace.Table, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortWithMoreRows, range: "A1:C10");
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Table("T");
        table.ShowTotalsRow = true;
        var expected = PackageEditor.ReadElements(PackageEditor.Save(wb), TablePart, "sortState").Single();

        table.Resize(table.RangeAddress.ToString());

        Assert.AreEqual((true, 2), (table.AutoFilter.Sorted, table.AutoFilter.SortColumn));
        AssertSortState(expected, wb, place);
    }

    [TestCase("A2:C5", true, 2)]
    [TestCase("B2:D9", true, 1)]
    [TestCase("C2:C5", false, 0)]
    [TestCase("B3:C9", false, 0)]
    [TestCase("B4:C9", false, 0)]
    [Issue("248")]
    public void Different_range_updates_the_sort_at_once(string range, bool isSorted, int sortColumn)
    {
        // The table must keep its header row.
        var places = range.Contains('2') ? Enum.GetValues<SortPlace>() : [SortPlace.Sheet];
        foreach (var place in places)
        {
            using var file = CreateSortedFile(place, SortByColor);
            using var wb = new XLWorkbook(file);

            ChangeRange(wb, place, range);

            var filter = GetFilter(wb, place);
            Assert.AreEqual(isSorted, filter.Sorted, place.ToString());
            if (isSorted)
                Assert.AreEqual(sortColumn, filter.SortColumn, place.ToString());

            AssertSortState(isSorted ? SortByColor : null, wb, place);
        }
    }

    [Test]
    [Issue("248")]
    public void Table_without_a_sorted_column_is_not_sorted([Values(SortPlace.Table, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, """<sortState ref="B3:C5"><sortCondition ref="C3:C5" /></sortState>""");
        using var wb = new XLWorkbook(file);

        ChangeRange(wb, place, "B2:B5");

        Assert.IsFalse(GetFilter(wb, place).Sorted);
        AssertSortState(null, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Sort_of_the_caller_stays_with_its_column([Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, "");
        using var wb = new XLWorkbook(file);
        GetFilter(wb, place).Sort(1);

        ChangeRange(wb, place, "A2:C5");
        Assert.AreEqual((true, 2), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn));

        ChangeRange(wb, place, "C2:C5");
        Assert.IsFalse(GetFilter(wb, place).Sorted);
    }

    [Test]
    [Issue("248")]
    public void Delete_of_the_header_row_removes_the_sort_state()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Row(2).Delete();

        Assert.IsFalse(wb.Worksheet(1).AutoFilter.Sorted);
        AssertSortState(null, wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Condition_with_the_header_row_is_kept([Values] SortPlace place)
    {
        const string sortState = """<sortState ref="B3:C5"><sortCondition ref="B2:B5" /></sortState>""";
        using var file = CreateSortedFile(place, sortState);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Row(1).Delete();
        ChangeRange(wb, place, "A1:D9");

        Assert.AreEqual((true, 2), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn));
        AssertSortState("""<sortState ref="B2:C4"><sortCondition ref="B1:B4" /></sortState>""", wb, place);
    }

    [Test]
    [Issue("248")]
    public void Table_that_hides_its_header_row_keeps_the_sort_state()
    {
        using var file = CreateSortedFile(SortPlace.Table, SortByColor);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Table("T").ShowHeaderRow = false;
        wb.Worksheet(1).Row(1).InsertRowsAbove(1);

        AssertSortState(SortByColor.Replace("5", "6").Replace("3", "4"), wb, SortPlace.Table);
    }

    [Test]
    [Issue("248")]
    public void Insert_that_expands_the_range_keeps_the_sort_with_its_column(
        [Values] SortPlace place,
        [Values("columns before", "columns after", "rows above", "rows below")] string change,
        [Values] bool isSortOfCaller)
    {
        using var file = CreateSortedFile(place, isSortOfCaller ? "" : """<sortState ref="B3:C5"><sortCondition ref="B3:B5" /></sortState>""");
        using var wb = new XLWorkbook(file);
        if (isSortOfCaller)
            GetFilter(wb, place).Sort(1);

        ExpandRange(wb, place, change);

        // The filter of a sheet keeps its cells. A table gets the new cells. The save of a sort of the caller has all cells
        // of the column.
        var isTable = place != SortPlace.Sheet;
        Assert.AreEqual((true, isTable && change == "columns before" ? 2 : 1), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn));
        using var saved = PackageEditor.Save(wb);
        var condition = PackageEditor.ReadElements(saved, isTable ? TablePart : SheetPart, "sortCondition").Single();
        var expected = change switch
        {
            "columns before" => isSortOfCaller ? "C2:C5" : "C3:C5",
            "rows above" when !isSortOfCaller => "B4:B6",
            "rows above" => isTable ? "B2:B6" : "B3:B6",
            "rows below" when isSortOfCaller && isTable => "B2:B6",
            _ => isSortOfCaller ? "B2:B5" : "B3:B5"
        };
        Assert.AreEqual($"""<sortCondition ref="{expected}" />""", condition);
    }

    [Test]
    [Issue("248")]
    public void Transposed_filter_is_not_sorted([Values] SortPlace place, [Values] bool isSortOfCaller, [Values] XLTransposeOptions option)
    {
        using var file = CreateSortedFile(place, isSortOfCaller ? "" : SortByColor);
        using var wb = new XLWorkbook(file);
        if (isSortOfCaller)
            GetFilter(wb, place).Sort(2);

        GetRange(wb, place).Transpose(option);

        Assert.IsFalse(GetFilter(wb, place).Sorted);
        Assert.AreEqual("B2:E3", GetFilter(wb, place).Range.RangeAddress.ToString());
        AssertSortState(null, wb, place);
    }

    [TestCase("B3:C5", true)]
    [TestCase("A2:C5", true)]
    [TestCase("A1:B2", true)]
    [TestCase("E1:F5", false)]
    [Issue("248")]
    public void Transpose_of_sorted_cells_removes_the_sort_state(string range, bool isRemoved)
    {
        foreach (var place in Enum.GetValues<SortPlace>())
        {
            using var file = CreateSortedFile(place, """<sortState ref="B2:C5"><sortCondition ref="B2:B5" /></sortState>""");
            using var wb = new XLWorkbook(file);

            wb.Worksheet(1).Range(range).Transpose(XLTransposeOptions.ReplaceCells);

            Assert.AreEqual(!isRemoved, GetFilter(wb, place).Sorted, place.ToString());
        }
    }

    [Test]
    [Issue("248")]
    public void Delete_of_all_data_rows_above_a_totals_row_removes_the_sort_state([Values(SortPlace.Table, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, SortWithMoreRows, range: "A1:C10");
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).Table("T").ShowTotalsRow = true;

        wb.Worksheet(1).Rows(2, 10).Delete();

        Assert.IsFalse(GetFilter(wb, place).Sorted);

        // The save needs a data row.
        wb.Worksheet(1).Row(2).InsertRowsAbove(1);
        AssertSortState(null, wb, place);
    }

    [Test]
    [Issue("248")]
    public void Shift_of_cells_before_a_part_of_a_table_does_not_move_the_sort_state([Values(SortPlace.Table, SortPlace.TableFilter)] SortPlace place)
    {
        const string sortState = """<sortState ref="A2:C10"><sortCondition ref="B2:B10" /></sortState>""";
        using var file = CreateSortedFile(place, sortState, range: "A1:C10");
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).Table("T").ShowTotalsRow = true;

        // The insert does not move the totals row.
        Assert.Throws<InvalidOperationException>(() => wb.Worksheet(1).Range("A1:A10").InsertColumnsBefore(1));

        Assert.AreEqual((true, 2), (GetFilter(wb, place).Sorted, GetFilter(wb, place).SortColumn));
        AssertSortState(sortState, wb, place);
    }

    [TestCase("insert of rows", """<sortState ref="A4:C7"><sortCondition ref="C4:C7" /></sortState>""", "2")]
    [TestCase("delete of a column", """<sortState ref="A2:B5"><sortCondition ref="B2:B5" /></sortState>""", "1")]
    [TestCase("sort", null, "2")]
    [TestCase("sort of other cells", """<sortState ref="A2:C5"><sortCondition ref="C2:C5" /></sortState>""", "2")]
    [Issue("248")]
    public void Removed_table_that_comes_back_has_the_settings_of_its_cells(string change, string expected, string expectedColumn)
    {
        const string settings = """<filterColumn colId="2" hiddenButton="1" /><sortState ref="A2:C5"><sortCondition ref="C2:C5" /></sortState>""";
        using var file = CreateSortedFile(SortPlace.TableFilter, settings, range: "A1:C5");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("T");
        ws.Tables.Remove("T");

        switch (change)
        {
            case "insert of rows":
                ws.Row(1).InsertRowsAbove(2);
                break;
            case "delete of a column":
                ws.Column(1).Delete();
                break;
            case "sort":
                ws.Range("A2:C5").Sort(1);
                break;
            default:
                ws.Range("E2:F5").Sort(1);
                break;
        }

        ws.Tables.Add(table);

        Assert.AreEqual(expected is not null, table.AutoFilter.Sorted);
        AssertSortState(expected, wb, SortPlace.TableFilter);
        AssertColumns($"""<filterColumn colId="{expectedColumn}" hiddenButton="1" />""", wb, SortPlace.TableFilter);
    }

    private static IXLRange GetRange(XLWorkbook wb, SortPlace place)
    {
        return place == SortPlace.Sheet ? wb.Worksheet(1).AutoFilter.Range : wb.Worksheet(1).Table("T");
    }

    private static void ExpandRange(XLWorkbook wb, SortPlace place, string change)
    {
        var range = GetRange(wb, place);
        switch (change)
        {
            case "columns before":
                range.InsertColumnsBefore(1, true);
                break;
            case "columns after":
                range.InsertColumnsAfter(1, true);
                break;
            case "rows above":
                range.InsertRowsAbove(1, true);
                break;
            default:
                range.InsertRowsBelow(1, true);
                break;
        }
    }

    private static void ChangeRange(XLWorkbook wb, SortPlace place, string range)
    {
        if (place == SortPlace.Sheet)
            wb.Worksheet(1).Range(range).SetAutoFilter();
        else
            wb.Worksheet(1).Table("T").Resize(range);
    }

    [Test]
    [Issue("248")]
    public void Sort_condition_of_Excel_2010_is_kept_and_moves([Values] SortPlace place)
    {
        const string sortState = $"""
            <sortState ref="B3:C5"><mc:AlternateContent xmlns:mc="{Compatibility}" xmlns:x14="{Excel2010}"><mc:Choice Requires="x14"><x14:sortCondition descending="1" sortBy="icon" ref="C3:C5" iconSet="3Stars" iconId="1" /></mc:Choice><mc:Fallback><sortCondition descending="1" ref="C3:C5" /></mc:Fallback></mc:AlternateContent></sortState>
            """;
        using var file = CreateSortedFile(place, sortState);
        using var wb = new XLWorkbook(file);
        var filter = GetFilter(wb, place);
        Assert.AreEqual((true, 2, XLSortOrder.Descending), (filter.Sorted, filter.SortColumn, filter.SortOrder));

        wb.Worksheet(1).Row(1).InsertRowsAbove(1);

        AssertSortState(Regex.Replace(sortState.Replace("3:", "4:").Replace("5\"", "6\""), " xmlns:\\w+=\"[^\"]*\"|\\b(mc|x14):", ""), wb, place);
    }

    /// <summary>
    /// The element that has the sort state. Excel writes the sort state of a table into the table, not into its filter.
    /// </summary>
    public enum SortPlace
    {
        Sheet,
        TableFilter,
        Table
    }

    private static IXLAutoFilter GetFilter(XLWorkbook wb, SortPlace place)
    {
        return place == SortPlace.Sheet ? wb.Worksheet(1).AutoFilter : wb.Worksheet(1).Table("T").AutoFilter;
    }

    /// <summary>
    /// Create a file with a filter. The format 0 has the blue color.
    /// </summary>
    /// <param name="place">The element that has the content.</param>
    /// <param name="filterContent">The children of the filter, or the sort state of the table.</param>
    /// <param name="rootNamespace">A namespace declaration for the root element of the part.</param>
    /// <param name="range">The range of the filter.</param>
    private static MemoryStream CreateSortedFile(SortPlace place, string filterContent, string rootNamespace = "", string range = "B2:C5")
    {
        var file = CreateFile(ws =>
        {
            ws.Range("H1:H2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Blue);
            if (place == SortPlace.Sheet)
                ws.Range(range).SetAutoFilter();
            else
                ws.Range(range).CreateTable("T");
        });

        if (filterContent.Length == 0)
            return file;

        var filter = $"""<x:autoFilter ref="{range}" />""";
        var content = $"""<x:autoFilter ref="{range}" xmlns="{PackageEditor.Main}" xmlns:mc="{Compatibility}">{filterContent}</x:autoFilter>""";
        if (place == SortPlace.Table)
            content = filter + filterContent.Replace("<sortState", $"""<sortState xmlns="{PackageEditor.Main}" """);

        var (part, root) = place == SortPlace.Sheet ? (SheetPart, "<x:worksheet") : (TablePart, "<x:table");
        return PackageEditor.Edit(file, part, xml => ReplaceFilter(xml, content).Replace($"{root} ", $"{root} {rootNamespace} "));
    }

    private static void AssertSortState(string expected, XLWorkbook wb, SortPlace place)
    {
        using var saved = PackageEditor.Save(wb);
        var root = PackageEditor.Read(saved, place == SortPlace.Sheet ? SheetPart : TablePart);
        XNamespace main = PackageEditor.Main;
        var parent = place == SortPlace.Table ? root : root.Element(main + "autoFilter")!;
        Assert.AreEqual(expected is null ? 0 : 1, parent.Elements(main + "sortState").Count(), place.ToString());
        Assert.AreEqual(expected is null ? 0 : 1, root.Descendants(main + "sortState").Count(), place.ToString());
        if (expected is not null)
            Assert.AreEqual(expected, PackageEditor.ReadElements(saved, place == SortPlace.Sheet ? SheetPart : TablePart, "sortState").Single(), place.ToString());
    }

    private static void AssertColor(MemoryStream file, string sortState, XLColor color)
    {
        var formatId = int.Parse(Regex.Match(sortState, "dxfId=\"(\\d+)\"").Groups[1].Value);
        StringAssert.Contains(color.Color.ToArgb().ToString("X"), PackageEditor.ReadElements(file, StylesPart, "dxf")[formatId]);
    }

    #endregion Sort state

    #region Buttons

    [Test]
    [Issue("248")]
    public void Settings_of_the_buttons_are_kept([Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place)
    {
        const string columns = """<filterColumn colId="0" showButton="0"><filters><filter val="1" /></filters></filterColumn><filterColumn colId="1" hiddenButton="1" />""";
        using var file = CreateSortedFile(place, columns);
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(XLFilterType.None, GetFilter(wb, place).Column(2).FilterType);

        AssertColumns(columns, wb, place);

        // The button does not depend on the condition.
        GetFilter(wb, place).Column(1).Clear(false);
        GetFilter(wb, place).Column(2).AddFilter("5", false);
        AssertColumns("""<filterColumn colId="0" showButton="0" /><filterColumn colId="1" hiddenButton="1"><filters><filter val="5" /></filters></filterColumn>""", wb, place);
    }

    [Test]
    [Issue("248")]
    public void Settings_of_the_buttons_move_with_their_columns([Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, """<filterColumn colId="1" hiddenButton="1" />""");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Column(3).InsertColumnsBefore(1);
        AssertColumns("""<filterColumn colId="2" hiddenButton="1" />""", wb, place);

        wb.Worksheet(1).Column(2).Delete();
        AssertColumns("""<filterColumn colId="1" hiddenButton="1" />""", wb, place);

        wb.Worksheet(1).Column(3).Delete();
        AssertColumns("", wb, place);
    }

    [Test]
    [Issue("248")]
    public void Copy_of_a_sheet_has_the_settings_of_the_buttons([Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place)
    {
        const string columns = """<filterColumn colId="0" showButton="0" /><filterColumn colId="1" hiddenButton="1" />""";
        using var file = CreateSortedFile(place, columns);
        using var wb = new XLWorkbook(file);
        using var target = new XLWorkbook();

        wb.Worksheet(1).CopyTo(target, "Copy");

        AssertColumns(columns, target, place);
    }

    [Test]
    [Issue("248")]
    public void Settings_of_columns_outside_of_the_range_are_not_saved()
    {
        using var file = CreateSortedFile(SortPlace.Sheet, """<filterColumn colId="0"><filters><filter val="1" /></filters></filterColumn><filterColumn colId="1" hiddenButton="1" />""");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Range("B2:B5").SetAutoFilter();

        AssertColumns("""<filterColumn colId="0"><filters><filter val="1" /></filters></filterColumn>""", wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Settings_of_the_columns_stay_with_their_columns_in_a_different_range([Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place)
    {
        using var file = CreateSortedFile(place, """<filterColumn colId="0"><filters><filter val="1" /></filters></filterColumn><filterColumn colId="1" hiddenButton="1" />""");
        using var wb = new XLWorkbook(file);

        ChangeRange(wb, place, "A2:C5");
        AssertColumns("""<filterColumn colId="1"><filters><filter val="1" /></filters></filterColumn><filterColumn colId="2" hiddenButton="1" />""", wb, place);

        ChangeRange(wb, place, "C2:D5");
        AssertColumns("""<filterColumn colId="0" hiddenButton="1" />""", wb, place);

        // The filter does not get the settings of the lost columns again.
        ChangeRange(wb, place, "A2:D5");
        AssertColumns("""<filterColumn colId="2" hiddenButton="1" />""", wb, place);
    }

    [Test]
    [Issue("248")]
    public void Settings_of_the_columns_stay_with_their_columns_after_an_insert_that_expands_the_range(
        [Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place,
        [Values("columns before", "columns after", "rows above", "rows below")] string change)
    {
        using var file = CreateSortedFile(place, """<filterColumn colId="0" hiddenButton="1" /><filterColumn colId="1"><filters><filter val="1" /></filters></filterColumn>""");
        using var wb = new XLWorkbook(file);

        ExpandRange(wb, place, change);

        // The filter of a sheet keeps its cells. A table gets the new column.
        var first = place == SortPlace.TableFilter && change == "columns before" ? 1 : 0;
        AssertColumns($"""<filterColumn colId="{first}" hiddenButton="1" /><filterColumn colId="{first + 1}"><filters><filter val="1" /></filters></filterColumn>""", wb, place);
    }

    private static void AssertColumns(string expected, XLWorkbook wb, SortPlace place)
    {
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(expected, string.Concat(PackageEditor.ReadElements(saved, place == SortPlace.Sheet ? SheetPart : TablePart, "filterColumn")));
    }

    #endregion Buttons

    #region Filters of Excel 2010

    // [MS-XLSX] 2.2.4.10 and 2.2.4.12 give the position of the alternate content. The first case is the text that Excel 16 saves.
    [TestCase("""<mc:AlternateContent><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="2" /></mc:Choice><mc:Fallback><customFilters><customFilter val="" /><customFilter operator="notEqual" val=" " /></customFilters></mc:Fallback></mc:AlternateContent>""")]
    [TestCase("""<mc:AlternateContent><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="1" /></mc:Choice></mc:AlternateContent>""")]
    [TestCase("""<mc:AlternateContent><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="1" /></mc:Choice><mc:Fallback><customFilters><customFilter val="1" /></customFilters></mc:Fallback></mc:AlternateContent>""")]
    [TestCase("""<mc:AlternateContent><mc:Choice Requires="x14"><filters><x14:filter val="1" /></filters></mc:Choice><mc:Fallback><customFilters><customFilter val="1" /></customFilters></mc:Fallback></mc:AlternateContent>""")]
    [TestCase("""<filters><mc:AlternateContent><mc:Choice Requires="x14"><x14:filter val="1" /></mc:Choice><mc:Fallback><filter val="1" /></mc:Fallback></mc:AlternateContent></filters>""")]
    [Issue("248")]
    public void Filter_of_Excel_2010_is_kept(string filter)
    {
        var column = $"""<filterColumn colId="1">{filter}</filterColumn>""";
        var expected = Regex.Replace(column, "\\b(mc|x14):", "");
        foreach (var place in new[] { SortPlace.Sheet, SortPlace.TableFilter })
        {
            using var file = CreateSortedFile(place, column, $"xmlns:x14=\"{Excel2010}\"");
            using var wb = new XLWorkbook(file);
            Assert.AreEqual(XLFilterType.Other, GetFilter(wb, place).Column(2).FilterType);
            AssertColumns(expected, wb, place);

            // The part of a new workbook does not have the namespaces of the file.
            using var target = new XLWorkbook();
            wb.Worksheet(1).CopyTo(target, "Copy");
            AssertColumns(expected, target, place);

            using var saved = PackageEditor.Save(target);
            var choice = PackageEditor.Read(saved, place == SortPlace.Sheet ? SheetPart : TablePart).Descendants(XName.Get("Choice", Compatibility)).Single();
            Assert.AreEqual(Excel2010, choice.GetNamespaceOfPrefix("x14")?.NamespaceName);
        }
    }

    [Test]
    [Issue("248")]
    public void Format_of_an_alternate_filter_gets_a_new_id([Values(SortPlace.Sheet, SortPlace.TableFilter)] SortPlace place, [Values] bool isOtherWorkbook)
    {
        const string column = """<filterColumn colId="0"><mc:AlternateContent><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="1" /></mc:Choice><mc:Fallback><colorFilter dxfId="0" /></mc:Fallback></mc:AlternateContent></filterColumn>""";
        using var file = CreateSortedFile(place, column, $"xmlns:x14=\"{Excel2010}\"");
        using var wb = new XLWorkbook(file);
        wb.Worksheet(1).ConditionalFormats.RemoveAll();

        // The other workbook has a different format with the same id.
        using var otherWb = new XLWorkbook();
        otherWb.AddWorksheet("Formats").Range("A1:A2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Red);
        if (isOtherWorkbook)
            wb.Worksheet(1).CopyTo(otherWb, "Copy");

        using var saved = PackageEditor.Save(isOtherWorkbook ? otherWb : wb);
        var sheetPart = isOtherWorkbook ? "xl/worksheets/sheet2.xml" : SheetPart;
        var filter = PackageEditor.ReadElements(saved, place == SortPlace.Sheet ? sheetPart : TablePart, "colorFilter").Single();
        AssertColor(saved, filter, XLColor.Blue);
    }

    [Test]
    [Issue("248")]
    public void Filter_of_Excel_2010_without_alternate_content_is_not_kept()
    {
        // The schema does not permit this position.
        const string column = """<filterColumn colId="0"><x14:iconFilter iconSet="3Stars" iconId="1" /></filterColumn>""";
        using var file = CreateSortedFile(SortPlace.Sheet, column, $"xmlns:x14=\"{Excel2010}\"");
        using var wb = new XLWorkbook(file);

        AssertColumns("", wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Alternate_filter_with_an_unknown_format_is_not_kept()
    {
        const string column = """<filterColumn colId="0"><mc:AlternateContent><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="1" /></mc:Choice><mc:Fallback><colorFilter dxfId="99" /></mc:Fallback></mc:AlternateContent></filterColumn>""";
        using var file = CreateSortedFile(SortPlace.Sheet, column, $"xmlns:x14=\"{Excel2010}\"");
        using var wb = new XLWorkbook(file);

        AssertColumns("", wb, SortPlace.Sheet);
    }

    [Test]
    [Issue("248")]
    public void Filter_without_the_namespace_that_it_requires_is_not_kept()
    {
        // The reader of the sheet does not give the namespaces of the root element, and no element of the filter has the prefix.
        const string column = """<filterColumn colId="0"><mc:AlternateContent><mc:Choice Requires="new"><filters blank="1" /></mc:Choice></mc:AlternateContent></filterColumn>""";
        using var file = CreateSortedFile(SortPlace.Sheet, column, "xmlns:new=\"urn:new\"");
        using var wb = new XLWorkbook(file);

        AssertColumns("", wb, SortPlace.Sheet);
    }

    #endregion Filters of Excel 2010

    #region Automatic colors

    [TestCase("""<patternFill patternType="solid"><fgColor auto="1" /><bgColor auto="1" /></patternFill>""")]
    [TestCase("""<patternFill patternType="solid"><bgColor auto="1" /></patternFill>""")]
    [TestCase("""<patternFill patternType="gray125"><fgColor auto="1" /></patternFill>""")]
    [TestCase("""<patternFill patternType="solid" />""")]
    [Issue("248")]
    public void Differential_fill_keeps_automatic_colors(string fill)
    {
        using var file = CreateFileWithFill(fill);
        using var wb = new XLWorkbook(file);

        AssertFill(fill, wb);
    }

    [Test]
    [Issue("248")]
    public void New_color_replaces_an_automatic_color()
    {
        using var file = CreateFileWithFill("""<patternFill patternType="solid"><fgColor auto="1" /><bgColor auto="1" /></patternFill>""");
        using var wb = new XLWorkbook(file);

        var fill = wb.Worksheet(1).ConditionalFormats.Single().Style.Fill;
        fill.BackgroundColor = XLColor.Red;
        AssertFill("""<patternFill patternType="solid"><fgColor auto="1" /><bgColor rgb="FFFF0000" /></patternFill>""", wb);

        fill.PatternColor = XLColor.Blue;
        AssertFill("""<patternFill patternType="solid"><fgColor rgb="FF0000FF" /><bgColor rgb="FFFF0000" /></patternFill>""", wb);

        fill.PatternColor = XLColor.NoColor;
        AssertFill("""<patternFill patternType="solid"><bgColor rgb="FFFF0000" /></patternFill>""", wb);
    }

    [Test]
    [Issue("248")]
    public void Copy_of_a_differential_fill_keeps_the_automatic_colors()
    {
        const string fill = """<patternFill patternType="solid"><fgColor auto="1" /><bgColor auto="1" /></patternFill>""";
        using var file = CreateFileWithFill(fill);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var style = ws.ConditionalFormats.Single().Style;

        ws.Range("K1:K2").AddConditionalFormat().WhenIsBlank().Fill = style.Fill;
        ws.ConditionalFormats.Remove(format => format.Range.RangeAddress.ToString() == "H1:H2");

        Assert.AreEqual("K1:K2", ws.ConditionalFormats.Single().Range.RangeAddress.ToString());
        AssertFill(fill, wb);
    }

    [Test]
    [Issue("248")]
    public void New_pattern_replaces_an_automatic_background()
    {
        using var file = CreateFileWithFill("""<patternFill patternType="none"><bgColor auto="1" /></patternFill>""");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).ConditionalFormats.Single().Style.Fill.PatternType = XLFillPatternValues.Solid;

        AssertFill("""<patternFill patternType="solid"><bgColor theme="1" /></patternFill>""", wb);
    }

    private static MemoryStream CreateFileWithFill(string fill)
    {
        var file = CreateFile(ws => ws.Range("H1:H2").AddConditionalFormat().WhenIsBlank().Fill.SetBackgroundColor(XLColor.Blue));
        return PackageEditor.Edit(file, StylesPart, xml => Regex.Replace(xml, "<(x:)?dxfs.*</(x:)?dxfs>", $"""<dxfs xmlns="{PackageEditor.Main}" count="1"><dxf><fill>{fill}</fill></dxf></dxfs>"""));
    }

    private static void AssertFill(string expected, XLWorkbook wb)
    {
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(new[] { $"<dxf><fill>{expected}</fill></dxf>" }, PackageEditor.ReadElements(saved, StylesPart, "dxf"));
    }

    #endregion Automatic colors

    #region Data outside of the sheet

    private static IEnumerable<TestCaseData> WideData
    {
        get
        {
            var objects = new[] { new { A = 1, B = 2 }, new { A = 3, B = 4 } };
            yield return Create<object>("objects", objects);
            yield return Create<object>("a longer second list", new[] { new[] { 1 }, new[] { 1, 2 } });
            yield return Create<object>("a longer second sequence", new[] { Enumerable.Range(1, 1).Select(static i => i), Enumerable.Range(1, 2).Select(static i => i) });

            yield return Create<object>("a second type with more properties", new object[] { new { A = 1 }, new { A = 1, B = 2 } });
            yield return Create<object>("a list and an object", new object[] { new[] { 1 }, new { A = 1, B = 2 } });
            yield return Create<object>("an empty record and an object", new object[] { null, new { A = 1, B = 2 } });
            yield return Create<object>("records with different columns", ReadRecords());
            yield return Create<object>("rows of two data tables", new[] { CreateDataTable(1).Rows[0], CreateDataTable(2).Rows[0] });

            static TestCaseData Create<T>(string name, IEnumerable data) => new TestCaseData(data).SetArgDisplayNames(name);
        }
    }

    private static List<IDataRecord> ReadRecords()
    {
        var records = new List<IDataRecord>();
        foreach (var columnCount in new[] { 1, 2 })
        {
            using var reader = CreateDataTable(columnCount).CreateDataReader();
            records.AddRange(reader.Cast<IDataRecord>());
        }

        return records;
    }

    private static DataTable CreateDataTable(int columnCount)
    {
        var data = new DataTable();
        for (var i = 0; i < columnCount; i++)
            data.Columns.Add($"Column{i}", typeof(int));

        data.Rows.Add(Enumerable.Range(0, columnCount).Cast<object>().ToArray());
        return data;
    }

    [TestCaseSource(nameof(WideData))]
    [Issue("248")]
    public void Data_with_too_many_columns_does_not_change_the_table(IEnumerable data)
    {
        AssertThrowsWithoutChange(table => table.AppendData(data));
        AssertThrowsWithoutChange(table => table.ReplaceData(data));
        AssertThrowsWithoutChange(table => table.AppendData(data.Cast<object>()));
        AssertThrowsWithoutChange(table => table.ReplaceData(data.Cast<object>()));
    }

    [Test]
    [Issue("248")]
    public void Typed_and_transposed_data_with_too_many_columns_does_not_change_the_table()
    {
        var objects = new[] { new { A = 1, B = 2 } };
        AssertThrowsWithoutChange(table => table.AppendData(objects));
        AssertThrowsWithoutChange(table => table.ReplaceData(objects));

        // Each record is a column of the transposed data.
        var lists = new[] { new[] { 1 }, new[] { 2 } };
        AssertThrowsWithoutChange(table => table.AppendData(lists, transpose: true));
        AssertThrowsWithoutChange(table => table.ReplaceData(lists, transpose: true));
    }

    [Test]
    [Issue("248")]
    public void Data_with_a_record_that_is_null_does_not_change_the_table()
    {
        var lists = new[] { new[] { 1 }, null };
        AssertThrowsWithoutChange<ArgumentNullException>(table => table.AppendData(lists));
        AssertThrowsWithoutChange<ArgumentNullException>(table => table.ReplaceData(lists));

        var rows = new[] { CreateDataTable(1).Rows[0], null };
        AssertThrowsWithoutChange<NullReferenceException>(table => table.AppendData(rows));
        AssertThrowsWithoutChange<NullReferenceException>(table => table.ReplaceData(rows));
    }

    [Test]
    [Issue("248")]
    public void Data_can_have_the_last_column_of_the_sheet()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableInLastColumn(wb);

        table.AppendData(new[] { new[] { 1 }.Select(static i => i) });
        table.AppendData(new[] { new[] { 2 } });
        table.AppendData(new[] { new[] { 3, 4 } }, transpose: true);
        Assert.AreEqual("XFD1:XFD6", table.RangeAddress.ToString());
        Assert.AreEqual(4, wb.Worksheet(1).Cell("XFD6").Value);

        table.ReplaceData(new[] { new { A = 5 } });
        Assert.AreEqual("XFD1:XFD2", table.RangeAddress.ToString());
        Assert.AreEqual(5, wb.Worksheet(1).Cell("XFD2").Value);
    }

    private static void AssertThrowsWithoutChange(Action<IXLTable> change)
    {
        AssertThrowsWithoutChange<ArgumentException>(change);
    }

    private static void AssertThrowsWithoutChange<TException>(Action<IXLTable> change)
        where TException : Exception
    {
        using var wb = new XLWorkbook();
        var table = CreateTableInLastColumn(wb);

        Assert.Throws<TException>(() => change(table));

        Assert.AreEqual("XFD1:XFD2", table.RangeAddress.ToString());
        Assert.AreEqual("Data", wb.Worksheet(1).Cell("XFD2").Value);
        Assert.AreEqual("Below", wb.Worksheet(1).Cell("XFD4").Value);
    }

    private static IXLTable CreateTableInLastColumn(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("XFD1").Value = "Header";
        ws.Cell("XFD2").Value = "Data";
        ws.Cell("XFD4").Value = "Below";
        return ws.Range("XFD1:XFD2").CreateTable("T");
    }

    #endregion Data outside of the sheet

    private static MemoryStream CreateFile(Action<IXLWorksheet> change)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B2").InsertData(new object[] { new[] { "First", "Second" }, new object[] { 1, 6 }, new object[] { 2, 5 }, new object[] { 3, 4 } });
        change(ws);
        return PackageEditor.Save(wb);
    }

    private static string ReplaceFilter(string xml, string replacement)
    {
        var changed = Regex.Replace(xml, "<x:autoFilter [^>]*/>", replacement);
        Assert.AreNotEqual(xml, changed);
        return changed;
    }
}
