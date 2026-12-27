using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// Tests for changes of an existing pivot table, its source and its place in the workbook.
/// </summary>
[TestFixture]
[Issue("186")]
internal class XLPivotTableChangeTests
{
    private const string ValuesField = XLConstants.PivotTable.ValuesSentinalLabel;

    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    #region Fields

    [Test]
    [Issue("226")]
    public void Field_can_be_on_only_one_axis()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Kind", "Type");

        Assert.Throws<ArgumentException>(() => pt.ColumnLabels.Add("City", "Town"));
        Assert.Throws<ArgumentException>(() => pt.ReportFilters.Add("City", "Town"));
        Assert.Throws<InvalidOperationException>(() => pt.RowLabels.Add("City"));
        Assert.Throws<ArgumentException>(() => pt.RowLabels.Add("Kind"));

        Assert.AreEqual(1, pt.RowLabels.Count());
        Assert.IsEmpty(pt.ColumnLabels);
        Assert.AreEqual("Type", pt.ReportFilters.Single().CustomName);
        Assert.AreEqual(XLPivotAxis.AxisRow, GetField(pt, "City").Axis);

        // A field can also have a value, and it can move to a different axis.
        pt.Values.Add("City", "Cities");
        pt.RowLabels.Remove("City");
        pt.ColumnLabels.Add("City");
        Save(wb).Dispose();
    }

    [Test]
    [Issue("226")]
    public void Captions_can_have_all_characters()
    {
        const string text = "a\u000Bb\n_x0041_";
        using var wb = CreateWorkbook(out var created);
        var pt = (XLPivotTable)created;
        pt.Name = text;
        pt.RowHeaderCaption = text;
        pt.ColumnHeaderCaption = text;
        pt.EmptyCellReplacement = text;
        pt.ErrorValueReplacement = text;
        pt.DataCaption = text;
        pt.RowLabels.Single().SubtotalCaption = text;

        using var loadedWorkbook = SaveAndLoad(wb);

        var loaded = (XLPivotTable)loadedWorkbook.Worksheet("P").PivotTables.Single();
        Assert.AreEqual(text, loaded.Name);
        Assert.AreEqual(text, loaded.RowHeaderCaption);
        Assert.AreEqual(text, loaded.ColumnHeaderCaption);
        Assert.AreEqual(text, loaded.EmptyCellReplacement);
        Assert.AreEqual(text, loaded.ErrorValueReplacement);
        Assert.AreEqual(text, loaded.DataCaption);
        Assert.AreEqual(text, loaded.RowLabels.Single().SubtotalCaption);
    }

    [Test]
    [Issue("226")]
    public void Load_and_save_keep_the_encoded_texts_of_a_file()
    {
        const string encoded = "a_x000B_b";
        const string text = "a\u000Bb";
        using var created = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Kind");
        using var file = Save(created);
        using (var package = SpreadsheetDocument.Open(file, true))
        {
            var definition = package.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts).Single().PivotTableDefinition!;
            definition.GrandTotalCaption = encoded;
            definition.PageStyle = encoded;
            definition.PivotTableStyleName = encoded;
            definition.VacatedStyle = encoded;
            definition.Tag = encoded;
            var field = definition.PivotFields!.Elements<PivotField>().First();
            field.UniqueMemberProperty = encoded;
            field.Items!.Elements<Item>().First().ItemName = encoded;
            var filter = definition.PageFields!.Elements<PageField>().Single();
            filter.Name = encoded;
            filter.Caption = encoded;
        }

        file.Position = 0;
        using var wb = new XLWorkbook(file);
        var loaded = (XLPivotTable)wb.Worksheet("P").PivotTables.Single();
        Assert.AreEqual(text, loaded.GrandTotalCaption);
        Assert.AreEqual(text, loaded.Tag);
        Assert.AreEqual(text, GetField(loaded, "City").Items[0].ItemUserCaption);
        Assert.AreEqual(text, loaded.Filters.Fields.Single().HierarchyDisplayName);

        var saved = GetPivotTableDefinition(wb);
        foreach (var name in new[] { "grandTotalCaption", "pageStyle", "pivotTableStyle", "vacatedStyle", "tag" })
            Assert.AreEqual(encoded, saved.Attribute(name)?.Value, name);

        var savedField = saved.Descendants(Main + "pivotField").First();
        Assert.AreEqual(encoded, savedField.Attribute("uniqueMemberProperty")?.Value);
        Assert.AreEqual(encoded, savedField.Descendants(Main + "item").First().Attribute("n")?.Value);
        var savedFilter = saved.Descendants(Main + "pageField").Single();
        Assert.AreEqual(encoded, savedFilter.Attribute("name")?.Value);
        Assert.AreEqual(encoded, savedFilter.Attribute("cap")?.Value);
    }

    [TestCase("_x0031_Table", "1Table")]
    [TestCase("1Table", "1Table")]
    [TestCase("_x000B_a", "\u000Ba")]
    [Issue("226")]
    public void Load_accepts_each_name(string encodedName, string expected)
    {
        using var created = CreateWorkbook(out _);
        using var file = Save(created);
        using (var package = SpreadsheetDocument.Open(file, true))
            package.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts).Single().PivotTableDefinition!.Name = encodedName;

        file.Position = 0;
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(expected, wb.Worksheet("P").PivotTables.Single().Name);
        Assert.True(wb.Worksheet("P").PivotTables.Contains(expected));

        using var loaded = SaveAndLoad(wb);
        Assert.AreEqual(expected, loaded.Worksheet("P").PivotTables.Single().Name);
    }

    [TestCase(false, true, "Values Kind", "0")]
    [TestCase(false, true, "Kind Values", null)]
    [TestCase(false, false, "Values Kind", "0")]
    [TestCase(false, false, "Kind Values", null)]
    [TestCase(true, true, "Values Kind", "0")]
    [TestCase(true, false, "Kind Values", null)]
    [Issue("226")]
    public void Load_keeps_the_position_of_the_values_field(bool isRowAxis, bool hasPosition, string fields, string expected)
    {
        using var created = CreateWorkbook(out var pt);
        pt.Values.Add("Price");
        pt.RowLabels.Clear();
        pt.ColumnLabels.Clear();
        foreach (var field in fields.Split(' '))
            GetLabels(pt).Add(field == "Values" ? ValuesField : field);

        using var file = Save(created);
        if (!hasPosition)
        {
            using var package = SpreadsheetDocument.Open(file, true);
            var part = package.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts).Single();
            part.PivotTableDefinition!.DataPosition = null;
        }

        file.Position = 0;
        using var wb = new XLWorkbook(file);
        Assert.AreEqual(expected, GetPivotTableDefinition(wb).Attribute("dataPosition")?.Value);

        // The next field goes after the values.
        var labels = GetLabels(wb.Worksheet("P").PivotTables.Single());
        labels.Add("Color");
        Assert.AreEqual(fields.StartsWith("Values") ? "0" : "1", GetPivotTableDefinition(wb).Attribute("dataPosition")?.Value);

        using var loaded = SaveAndLoad(wb);
        GetLabels(loaded.Worksheet("P").PivotTables.Single()).Remove("Kind");
        Assert.AreEqual("0", GetPivotTableDefinition(loaded).Attribute("dataPosition")?.Value);

        IXLPivotFields GetLabels(IXLPivotTable pivotTable) => isRowAxis ? pivotTable.RowLabels : pivotTable.ColumnLabels;
    }

    #endregion

    #region Delete

    [Test]
    public void Save_deletes_part_of_deleted_pivot_table_with_own_cache()
    {
        using var created = CreateWorkbook(out _);
        using var wb = SaveAndLoad(created);

        wb.Worksheet("P").PivotTables.Delete("pt");

        using var ms = Save(wb);
        using (var package = SpreadsheetDocument.Open(ms, false))
        {
            Assert.IsEmpty(package.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts));
            Assert.IsEmpty(package.WorkbookPart.PivotTableCacheDefinitionParts);
        }

        using var loaded = new XLWorkbook(ms);
        Assert.IsEmpty(loaded.Worksheet("P").PivotTables);
    }

    [Test]
    public void Save_deletes_part_of_deleted_pivot_table_with_shared_cache()
    {
        using var created = CreateWorkbook(out var pt);
        var other = pt.Worksheet.PivotTables.Add("other", pt.Worksheet.Cell("H5"), pt.PivotCache);
        other.Values.Add("Amount");
        using var wb = SaveAndLoad(created);

        wb.Worksheet("P").PivotTables.Delete("pt");

        using var loaded = SaveAndLoad(wb);
        Assert.AreEqual("other", loaded.Worksheet("P").PivotTables.Single().Name);
    }

    [Test]
    public void New_pivot_table_can_replace_all_deleted_pivot_tables()
    {
        using var created = CreateWorkbook(out _);
        using var wb = SaveAndLoad(created);
        var ws = wb.Worksheet("P");

        ws.PivotTables.DeleteAll();
        var pt = ws.PivotTables.Add("pt", ws.Cell("C3"), wb.Worksheet("Data").Range("A1:E4"));
        pt.Values.Add("Price");

        using var loaded = SaveAndLoad(wb);
        var loadedTable = loaded.Worksheet("P").PivotTables.Single();
        Assert.AreEqual("Price", loadedTable.Values.Single().SourceName);
        Assert.AreEqual("C3", loadedTable.TargetCell.Address.ToString());
    }

    #endregion

    #region Remove a field

    [Test]
    public void Remove_of_filter_changes_only_that_field()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");

        pt.ReportFilters.Remove("Color");

        Assert.AreEqual(XLPivotAxis.AxisRow, GetField(pt, "City").Axis);
        Assert.IsNull(GetField(pt, "Color").Axis);
        Assert.IsNull(GetField(pt, "Color").Name);
        Assert.DoesNotThrow(() => pt.ReportFilters.Add("Color"));
        using var loaded = SaveAndLoad(wb);
        var loadedTable = loaded.Worksheet("P").PivotTables.Single();
        Assert.AreEqual("City", loadedTable.RowLabels.Single().SourceName);
        Assert.AreEqual("Color", loadedTable.ReportFilters.Single().SourceName);
    }

    [Test]
    public void Field_has_each_item_once_after_move_to_another_axis()
    {
        using var wb = CreateWorkbook(out var pt);

        pt.RowLabels.Remove("City");
        pt.ColumnLabels.Add("City");

        CollectionAssert.AreEqual(new int?[] { 0, 1 }, GetField(pt, "City").Items.Select(i => i.ItemIndex));
    }

    [Test]
    public void Field_moved_to_filters_has_item_for_automatic_subtotal()
    {
        // The row labels of ClosedXML have no subtotal. Excel repairs a page field without the default item.
        using var wb = CreateWorkbook(out var pt);

        pt.RowLabels.Remove("City");
        pt.ReportFilters.Add("City");

        var types = GetField(pt, "City").Items.Select(i => i.ItemType);
        CollectionAssert.AreEqual(new[] { XLPivotItemType.Data, XLPivotItemType.Data, XLPivotItemType.Default }, types);
    }

    [TestCase("remove")]
    [TestCase("clear")]
    [TestCase("remove column")]
    [TestCase("loaded")]
    public void Removed_label_has_an_item_for_its_automatic_subtotal(string change)
    {
        // Excel repairs a workbook when a field declares a subtotal but has no item for it.
        using var created = CreateWorkbook(out var createdTable);
        if (change == "remove column")
        {
            createdTable.RowLabels.Remove("City");
            createdTable.ColumnLabels.Add("City");
        }

        // The file has the attribute defaultSubtotal="0" for the label.
        using var loaded = SaveAndLoad(created);
        var wb = change == "loaded" ? loaded : created;
        var pt = wb.Worksheet("P").PivotTables.Single();
        Assert.IsEmpty(GetField(pt, "City").Subtotals);

        if (change == "clear")
            pt.RowLabels.Clear();
        else if (change == "remove column")
            pt.ColumnLabels.Remove("City");
        else
            pt.RowLabels.Remove("City");

        var pivotFields = GetPivotTableDefinition(wb).Element(Main + "pivotFields").Elements(Main + "pivotField").ToList();
        var fieldsWithItems = pivotFields.Where(f => f.Element(Main + "items") is not null).ToList();
        Assert.AreEqual(1, fieldsWithItems.Count);
        Assert.AreNotEqual("0", fieldsWithItems[0].Attribute("defaultSubtotal")?.Value);
        CollectionAssert.AreEqual(new[] { null, null, "default" },
            fieldsWithItems[0].Element(Main + "items").Elements(Main + "item").Select(i => i.Attribute("t")?.Value));
    }

    [Test]
    public void Position_of_values_field_follows_the_remove_of_a_field_before_it()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ColumnLabels.Add("Kind");
        pt.Values.Add("Price");
        Assert.AreEqual("1", GetPivotTableDefinition(wb).Attribute("dataPosition")?.Value);

        pt.ColumnLabels.Remove("Kind");

        Assert.AreEqual("0", GetPivotTableDefinition(wb).Attribute("dataPosition")?.Value);
    }

    [Test]
    public void Position_of_values_field_is_set_when_a_loaded_axis_gets_a_field()
    {
        using var created = CreateWorkbook(out var createdTable);
        createdTable.Values.Add("Price");
        using var wb = SaveAndLoad(created);

        wb.Worksheet("P").PivotTables.Single().ColumnLabels.Add("Kind");

        Assert.AreEqual("0", GetPivotTableDefinition(wb).Attribute("dataPosition")?.Value);
    }

    [Test]
    public void Removed_filter_has_no_hidden_items()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Kind").AddSelectedValue("x").AddSelectedValue("z");
        Assert.True(GetField(pt, "Kind").Items.Any(i => i.Hidden));

        pt.ReportFilters.Remove("Kind");

        Assert.False(GetField(pt, "Kind").Items.Any(i => i.Hidden));
        Assert.False(GetField(pt, "Kind").MultipleItemSelectionAllowed);
    }

    [Test]
    public void Removed_label_with_subtotal_functions_has_only_the_automatic_subtotal()
    {
        // Excel repairs a page field without the default item.
        using var wb = CreateWorkbook(out var pt);
        pt.RowLabels.Get("City").AddSubtotal(XLSubtotalFunction.Sum).AddSubtotal(XLSubtotalFunction.Average);

        pt.RowLabels.Remove("City");
        pt.ReportFilters.Add("City");

        CollectionAssert.AreEqual(new[] { XLSubtotalFunction.Automatic }, GetField(pt, "City").Subtotals);
        var types = GetField(pt, "City").Items.Select(i => i.ItemType);
        CollectionAssert.AreEqual(new[] { XLPivotItemType.Data, XLPivotItemType.Data, XLPivotItemType.Default }, types);
    }

    [Test]
    public void Removed_label_with_automatic_subtotal_without_item_gets_the_item()
    {
        // A file without the attribute defaultSubtotal declares the automatic subtotal, also for a field with other subtotals.
        using var wb = CreateWorkbook(out var pt);
        pt.RowLabels.Get("City").AddSubtotal(XLSubtotalFunction.Sum);
        GetField(pt, "City").Subtotals.Add(XLSubtotalFunction.Automatic);

        pt.RowLabels.Remove("City");

        CollectionAssert.AreEqual(new[] { XLSubtotalFunction.Automatic }, GetField(pt, "City").Subtotals);
        var types = GetField(pt, "City").Items.Select(i => i.ItemType);
        CollectionAssert.AreEqual(new[] { XLPivotItemType.Data, XLPivotItemType.Data, XLPivotItemType.Default }, types);
    }

    [Test]
    public void Subtotal_function_has_one_item()
    {
        using var wb = CreateWorkbook(out var pt);

        pt.RowLabels.Get("City").AddSubtotal(XLSubtotalFunction.Sum).AddSubtotal(XLSubtotalFunction.Sum);

        Assert.AreEqual(1, GetField(pt, "City").Items.Count(i => i.ItemType == XLPivotItemType.Sum));
    }

    [Test]
    public void Add_of_value_removes_the_items_of_both_axes()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Amount", "Min").SetSummaryFormula(XLPivotSummary.Minimum);
        pt.Values.Add("Amount", "Max").SetSummaryFormula(XLPivotSummary.Maximum);
        var table = (XLPivotTable)pt;
        table.RowAxis.AddItem(new XLPivotFieldAxisItem(XLPivotItemType.Data, 0, new List<int> { 0 }));
        table.ColumnAxis.AddItem(new XLPivotFieldAxisItem(XLPivotItemType.Data, 0, new List<int> { 0 }));

        pt.Values.Add("Amount", "Average").SetSummaryFormula(XLPivotSummary.Average);

        // The field of the values is on the column axis. The cells have no value for the new field, so no axis item is correct.
        Assert.IsEmpty(table.RowAxis.Items);
        Assert.IsEmpty(table.ColumnAxis.Items);
    }

    [Test]
    public void Remove_of_label_keeps_value_of_same_field()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("City", "cnt").SetSummaryFormula(XLPivotSummary.Count);

        pt.RowLabels.Remove("City");

        Assert.True(GetField(pt, "City").DataField);
    }

    [Test]
    public void Remove_of_value_keeps_label_of_same_field()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("City", "cnt").SetSummaryFormula(XLPivotSummary.Count);

        pt.Values.Remove("cnt");

        Assert.AreEqual(XLPivotAxis.AxisRow, GetField(pt, "City").Axis);
        Assert.AreEqual("City", GetField(pt, "City").Name);
        Assert.False(GetField(pt, "City").DataField);
        Assert.True(GetField(pt, "Amount").DataField);
    }

    [Test]
    public void Remove_of_value_keeps_flag_when_another_value_uses_field()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Amount", "second");

        pt.Values.Remove("second");
        Assert.True(GetField(pt, "Amount").DataField);

        pt.Values.Remove("Amount");
        Assert.False(GetField(pt, "Amount").DataField);
    }

    [Test]
    public void Clear_of_values_removes_data_field_flags()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Price");

        pt.Values.Clear();

        Assert.IsEmpty(pt.Values);
        Assert.False(((XLPivotTable)pt).PivotFields.Any(f => f.DataField));
        Assert.AreEqual(XLPivotAxis.AxisRow, GetField(pt, "City").Axis);
    }

    [Test]
    public void Values_field_is_on_axis_only_with_several_values()
    {
        // Excel crashes, when an axis has the values field, but the pivot table has only one value.
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Price");
        pt.Values.Add("Price", "Max price").SetSummaryFormula(XLPivotSummary.Maximum);

        pt.Values.Remove("Max price");
        Assert.True(pt.ColumnLabels.Contains(ValuesField));

        pt.Values.Remove("Price");
        Assert.False(pt.ColumnLabels.Contains(ValuesField));
        Assert.IsNull(((XLPivotTable)pt).DataPosition);

        pt.Values.Add("Price");
        Assert.True(pt.ColumnLabels.Contains(ValuesField));
    }

    [TestCase("clear columns")]
    [TestCase("remove from columns")]
    [TestCase("clear rows")]
    [TestCase("remove from rows")]
    public void Values_field_goes_to_column_labels_when_several_values_remain(string change)
    {
        // Excel can't open a file with two values and no values field.
        using var wb = CreateWorkbook(out var pt);
        pt.ColumnLabels.Add("Kind");
        var isOnRows = change.EndsWith("rows");
        if (isOnRows)
            pt.RowLabels.Add(ValuesField);

        pt.Values.Add("Price");

        var labels = isOnRows ? pt.RowLabels : pt.ColumnLabels;
        if (change.StartsWith("clear"))
            labels.Clear();
        else
            labels.Remove(ValuesField);

        Assert.False(pt.RowLabels.Contains(ValuesField));
        var definition = GetPivotTableDefinition(wb);
        var position = change == "clear columns" ? 0 : 1;
        var columnFields = definition.Element(Main + "colFields").Elements(Main + "field").Select(f => f.Attribute("x")?.Value).ToList();
        Assert.AreEqual(position + 1, columnFields.Count);
        Assert.AreEqual("-2", columnFields[position]);
        Assert.AreEqual(position.ToString(), definition.Attribute("dataPosition")?.Value);
        Assert.IsNull(definition.Attribute("dataOnRows"));
    }

    [Test]
    public void Add_of_values_field_moves_it_when_pivot_table_has_several_values()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Price");

        pt.ColumnLabels.Remove(ValuesField);
        pt.RowLabels.Add(ValuesField);

        Assert.IsEmpty(pt.ColumnLabels);
        CollectionAssert.AreEqual(new[] { "City", ValuesField }, pt.RowLabels.Select(l => l.SourceName));
        Assert.True(((XLPivotTable)pt).DataOnRows);
        Assert.AreEqual(1, ((XLPivotTable)pt).DataPosition);

        pt.ColumnLabels.Add("Kind");
        pt.ColumnLabels.Add(ValuesField);

        CollectionAssert.AreEqual(new[] { "City" }, pt.RowLabels.Select(l => l.SourceName));
        CollectionAssert.AreEqual(new[] { "Kind", ValuesField }, pt.ColumnLabels.Select(l => l.SourceName));
    }

    [Test]
    public void Second_add_of_values_field_throws_when_pivot_table_has_one_value()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.RowLabels.Add(ValuesField);

        Assert.Throws<ArgumentException>(() => pt.ColumnLabels.Add(ValuesField));

        Assert.True(pt.RowLabels.Contains(ValuesField));
    }

    [Test]
    public void Remove_of_field_removes_axis_items_that_file_has()
    {
        TestHelper.LoadAndAssert(wb =>
        {
            var pt = (XLPivotTable)wb.Worksheets.SelectMany(ws => ws.PivotTables)
                .First(p => ((XLPivotTable)p).RowAxis.Items.Count > 0 && p.RowLabels.Any());

            ((IXLPivotTable)pt).RowLabels.Remove(((IXLPivotTable)pt).RowLabels.First().SourceName);

            Assert.IsEmpty(pt.RowAxis.Items);
        }, @"Other\PivotTableReferenceFiles\VersioningAttributes\inputfile.xlsx");
    }

    [Test]
    public void Add_of_field_removes_axis_items_that_file_has()
    {
        TestHelper.LoadAndAssert(wb =>
        {
            var pt = (XLPivotTable)wb.Worksheets.SelectMany(ws => ws.PivotTables)
                .First(p => ((XLPivotTable)p).RowAxis.Items.Count > 0 && p.RowLabels.Any());
            var newField = pt.PivotCache.FieldNames.First(name =>
                pt.PivotCache.TryGetFieldIndex(name, out var index) && !pt.IsFieldUsedOnAxis(index));

            ((IXLPivotTable)pt).RowLabels.Add(newField);

            Assert.IsEmpty(pt.RowAxis.Items);
        }, @"Other\PivotTableReferenceFiles\VersioningAttributes\inputfile.xlsx");
    }

    // The count of the filters is a multiple of the wrap, or it is not.
    [TestCase(XLFilterAreaOrder.DownThenOver, 2, 1, 1, 1)]
    [TestCase(XLFilterAreaOrder.DownThenOver, 2, 2, 2, 1)]
    [TestCase(XLFilterAreaOrder.DownThenOver, 2, 3, 2, 2)]
    [TestCase(XLFilterAreaOrder.DownThenOver, 1, 3, 1, 3)]
    [TestCase(XLFilterAreaOrder.DownThenOver, 0, 3, 3, 1)]
    [TestCase(XLFilterAreaOrder.OverThenDown, 2, 1, 1, 1)]
    [TestCase(XLFilterAreaOrder.OverThenDown, 2, 2, 1, 2)]
    [TestCase(XLFilterAreaOrder.OverThenDown, 2, 3, 2, 2)]
    [TestCase(XLFilterAreaOrder.OverThenDown, 1, 3, 3, 1)]
    [TestCase(XLFilterAreaOrder.OverThenDown, 0, 3, 1, 3)]
    public void Pivot_table_has_place_for_filters_with_page_wrap(XLFilterAreaOrder order, int wrap, int filterCount, int rowCount, int columnCount)
    {
        using var created = CreateWorkbook(out var createdTable);
        createdTable.SetFilterAreaOrder(order).SetFilterFieldsPageWrap(wrap);
        foreach (var name in new[] { "Color", "Kind", "Price" }.Take(filterCount))
            createdTable.ReportFilters.Add(name);

        // The filters start in A5. One blank row is between them and the pivot table.
        var location = GetPivotTableDefinition(created).Element(Main + "location");
        var tableRow = 5 + rowCount + 1;
        Assert.AreEqual($"A{tableRow}", location.Attribute("ref")?.Value);
        Assert.AreEqual(rowCount.ToString(), location.Attribute("rowPageCount")?.Value);
        Assert.AreEqual(columnCount.ToString(), location.Attribute("colPageCount")?.Value);

        using var wb = SaveAndLoad(created);
        var pt = wb.Worksheet("P").PivotTables.Single();

        // An insert in the row of the first filter moves all cells. An insert below that row does not.
        pt.Worksheet.Row(5).InsertRowsAbove(1);
        pt.Worksheet.Row(7).InsertRowsAbove(1);
        Assert.AreEqual($"A{tableRow + 1}", ((XLPivotTable)pt).Area.ToString());
        Assert.AreEqual("A6", pt.TargetCell.Address.ToString());

        pt.ReportFilters.Clear();
        Assert.AreEqual("A6", ((XLPivotTable)pt).Area.ToString());
    }

    [TestCase("order,wrap,filters")]
    [TestCase("order,filters,wrap")]
    [TestCase("wrap,order,filters")]
    [TestCase("wrap,filters,order")]
    [TestCase("filters,order,wrap")]
    [TestCase("filters,wrap,order")]
    public void Filter_layout_keeps_first_cell_of_filters(string calls)
    {
        using var wb = CreateWorkbook(out var pt);
        foreach (var call in calls.Split(','))
        {
            if (call == "order")
                pt.FilterAreaOrder = XLFilterAreaOrder.OverThenDown;
            else if (call == "wrap")
                pt.FilterFieldsPageWrap = 2;
            else
            {
                foreach (var name in new[] { "Color", "Kind", "Price" })
                    pt.ReportFilters.Add(name);
            }

            Assert.AreEqual("A5", pt.TargetCell.Address.ToString());
        }

        // Two rows with filters and one blank row are above the pivot table.
        Assert.AreEqual("A8", ((XLPivotTable)pt).Area.ToString());

        using var loaded = SaveAndLoad(wb);
        var loadedTable = loaded.Worksheet("P").PivotTables.Single();
        Assert.AreEqual("A8", ((XLPivotTable)loadedTable).Area.ToString());
        Assert.AreEqual("A5", loadedTable.TargetCell.Address.ToString());
    }

    [Test]
    public void Filter_layout_moves_pivot_table_without_enough_rows_for_filters()
    {
        // A file can have an area without enough rows for the filters above it.
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        pt.ReportFilters.Add("Kind");
        ((XLPivotTable)pt).Area = Area.Parse("A2");

        pt.FilterFieldsPageWrap = 2;
        Assert.AreEqual("A2", ((XLPivotTable)pt).Area.ToString());

        pt.FilterAreaOrder = XLFilterAreaOrder.OverThenDown;
        Assert.AreEqual("A3", ((XLPivotTable)pt).Area.ToString());
    }

    [Test]
    public void Copy_has_place_for_filters_with_page_wrap()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.SetFilterAreaOrder(XLFilterAreaOrder.OverThenDown).SetFilterFieldsPageWrap(2);
        foreach (var name in new[] { "Color", "Kind", "Price" })
            pt.ReportFilters.Add(name);

        var copy = pt.CopyTo(wb.AddWorksheet().Cell("B3"));

        Assert.AreEqual("B3", copy.TargetCell.Address.ToString());
        Assert.AreEqual("B6", ((XLPivotTable)copy).Area.ToString());
    }

    [Test]
    public void Pivot_table_stays_when_not_all_filters_move()
    {
        // The filters are in A5:B5 and D5:E5. The pivot table is in A7:B9.
        using var wb = CreateWorkbook(out var pt);
        pt.SetFilterAreaOrder(XLFilterAreaOrder.OverThenDown);
        pt.ReportFilters.Add("Color");
        pt.ReportFilters.Add("Kind");
        var table = (XLPivotTable)pt;
        table.Area = Area.Parse("A7:B9");
        var ws = pt.Worksheet;

        ws.Range("A1:D1").InsertRowsAbove(1);
        ws.Range("A1:D1").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreEqual("A7:B9", table.Area.ToString());

        ws.Range("A1:E1").InsertRowsAbove(1);
        Assert.AreEqual("A8:B10", table.Area.ToString());
        ws.Range("A1:E1").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreEqual("A7:B9", table.Area.ToString());
    }

    [TestCase("A3")]
    [TestCase("A2")]
    public void Pivot_table_with_filters_in_first_row_moves(string area)
    {
        // A file can have an area without enough rows for the filters and the blank row above it.
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        ((XLPivotTable)pt).Area = Area.Parse(area);
        var ws = pt.Worksheet;
        Assert.AreEqual("A1", pt.TargetCell.Address.ToString());

        ws.Row(1).InsertRowsAbove(2);
        ws.Column(1).InsertColumnsBefore(1);
        Assert.AreEqual(Area.Parse(area).ShiftRows(2).ShiftColumns(1), ((XLPivotTable)pt).Area);

        ws.Row(1).Delete();
        ws.Column(1).Delete();
        Assert.AreEqual(Area.Parse(area).ShiftRows(1), ((XLPivotTable)pt).Area);
    }

    [Test]
    public void Clear_of_filters_moves_pivot_table_back()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        pt.ReportFilters.Add("Kind");

        pt.ReportFilters.Clear();

        Assert.AreEqual("A5", ((XLPivotTable)pt).Area.ToString());
    }

    [Test]
    public void Clear_of_filters_does_not_move_pivot_table_out_of_sheet()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        ((XLPivotTable)pt).Area = new Area(1, 1, 1, 1);

        pt.ReportFilters.Clear();

        Assert.AreEqual("A1", ((XLPivotTable)pt).Area.ToString());
    }

    #endregion

    #region Refresh

    [Test]
    public void Refresh_keeps_place_of_pivot_table_with_filters()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");

        pt.PivotCache.Refresh();

        Assert.AreEqual("A5", pt.TargetCell.Address.ToString());
        Assert.AreEqual("A7", ((XLPivotTable)pt).Area.ToString());
    }

    [Test]
    public void Refresh_removes_values_field_when_one_value_remains()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Price");
        wb.Worksheet("Data").Cell("E1").Value = "Cost";

        pt.PivotCache.Refresh();

        Assert.AreEqual("Amount", pt.Values.Single().SourceName);
        Assert.AreEqual("City", pt.RowLabels.Single().SourceName);
        Assert.IsEmpty(pt.ColumnLabels);
    }

    [Test]
    public void Refresh_keeps_values_field_with_several_values()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.RowLabels.Add(ValuesField);
        pt.Values.Add("Price");
        pt.Values.Add("Color", "Colors").SetSummaryFormula(XLPivotSummary.Count);
        wb.Worksheet("Data").Cell("C1").Value = "Shade";

        pt.PivotCache.Refresh();

        CollectionAssert.AreEqual(new[] { "Amount", "Price" }, pt.Values.Select(v => v.SourceName));
        CollectionAssert.AreEqual(new[] { "City", ValuesField }, pt.RowLabels.Select(v => v.SourceName));
    }

    #endregion

    #region Source

    [TestCase(true)]
    [TestCase(false)]
    [Issue("226")]
    public void Table_without_a_header_row_gives_its_field_names_and_all_records(bool showTotalsRow)
    {
        using var wb = new XLWorkbook();
        var table = wb.AddWorksheet("Data").Cell("B3").InsertData(new object[] { ("City", "Amount"), ("Rome", 1), ("Oslo", 2) }).CreateTable("T");
        table.ShowTotalsRow = showTotalsRow;
        table.ShowHeaderRow = false;

        var pt = wb.AddWorksheet("P").PivotTables.Add("pt", wb.Worksheet("P").Cell("A5"), table);

        CollectionAssert.AreEqual(new[] { "City", "Amount" }, pt.PivotCache.FieldNames);
        var cache = (XLPivotCache)pt.PivotCache;
        Assert.AreEqual(2, cache.GetFieldValues(0).Count);
        Assert.AreEqual("Rome", cache.GetFieldSharedItems(0)[0].GetText());

        // The next refresh finds the same fields.
        pt.RowLabels.Add("City");
        table.ShowHeaderRow = true;
        pt.PivotCache.Refresh();
        Assert.AreEqual("City", pt.RowLabels.Single().SourceName);
        Assert.AreEqual(2, cache.GetFieldValues(0).Count);
        Save(wb).Dispose();
    }

    [Test]
    public void Table_source_does_not_have_totals_row()
    {
        using var wb = new XLWorkbook();
        var table = AddData(wb).CreateTable("Sales");
        table.ShowTotalsRow = true;
        table.Field("City").TotalsRowLabel = "Total";
        var ws = wb.AddWorksheet("P");

        var pt = ws.PivotTables.Add("pt", ws.Cell("A5"), table);

        var cache = (XLPivotCache)pt.PivotCache;
        Assert.AreEqual(3, cache.RecordCount);
        CollectionAssert.AreEqual(new XLCellValue[] { "Rome", "Oslo" }, cache.GetFieldSharedItems(0).GetCellValues());
    }

    [Test]
    public void Source_area_moves_with_cells()
    {
        using var wb = CreateWorkbook(out var pt);
        var data = wb.Worksheet("Data");

        data.Row(1).InsertRowsAbove(2);
        Assert.AreEqual("Data!A3:E6", GetSource(pt));

        data.Column(1).InsertColumnsBefore(1);
        Assert.AreEqual("Data!B3:F6", GetSource(pt));

        data.Row(5).InsertRowsAbove(1);
        Assert.AreEqual("Data!B3:F7", GetSource(pt));

        data.Rows(1, 2).Delete();
        Assert.AreEqual("Data!B1:F5", GetSource(pt));

        data.Column(1).Delete();
        Assert.AreEqual("Data!A1:E5", GetSource(pt));

        pt.PivotCache.Refresh();
        CollectionAssert.AreEqual(new[] { "City", "Kind", "Color", "Amount", "Price" }, pt.PivotCache.FieldNames);
        Assert.AreEqual("City", pt.RowLabels.Single().SourceName);
    }

    [Test]
    public void Source_area_stays_when_change_has_no_area_for_all_cells()
    {
        using var wb = CreateWorkbook(out var pt);
        var data = wb.Worksheet("Data");

        // Moves only two columns of the source.
        data.Range("A1:B1").InsertRowsAbove(1);
        Assert.AreEqual("Data!A1:E4", GetSource(pt));

        // Another sheet has the same area.
        wb.Worksheet("P").Row(1).InsertRowsAbove(2);
        Assert.AreEqual("Data!A1:E4", GetSource(pt));

        data.Range("A1:F5").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreEqual("Data!A1:E4", GetSource(pt));
    }

    // The delete removes the whole source.
    [TestCase("rows 3:6", "C3:G6")]
    [TestCase("rows 1:8", "C3:G6")]
    [TestCase("rows 1:1,3:6", "C3:G6")]
    [TestCase("columns C:G", "C3:G6")]
    [TestCase("columns A:H", "C3:G6")]
    [TestCase("rows of the range B2:H7", "C3:G6")]
    [TestCase("columns of the range B2:H7", "C3:G6")]

    // A part of the source remains.
    [TestCase("rows 1:4", "C1:G2")]
    [TestCase("rows 5:9", "C3:G4")]
    [TestCase("rows 1:1,4:4,6:6", "C2:G3")]
    [TestCase("columns A:D", "A3:C6")]
    [TestCase("columns A:A,D:D,G:G", "B3:D6")]
    [TestCase("rows of the range C3:D6", "E3:G6")]
    [TestCase("rows of the range C5:G5", "C3:G5")]

    // The delete moves only a part of the source.
    [TestCase("rows of the range C1:D2", "C3:G6")]
    public void Source_area_after_delete_of_many_parts(string parts, string expectedArea)
    {
        using var wb = CreateWorkbook(out var pt);
        var data = wb.Worksheet("Data");
        data.Row(1).InsertRowsAbove(2);
        data.Column(1).InsertColumnsBefore(2);
        Assert.AreEqual("Data!C3:G6", GetSource(pt));

        var area = parts.Split(' ').Last();
        if (parts.StartsWith("rows of the range"))
            data.Range(area).Rows().Delete();
        else if (parts.StartsWith("columns of the range"))
            data.Range(area).Columns().Delete();
        else if (parts.StartsWith("rows"))
            data.Rows(area).Delete();
        else
            data.Columns(area).Delete();
        Assert.AreEqual($"Data!{expectedArea}", GetSource(pt));

        // The next change moves the source again.
        data.Row(1).InsertRowsAbove(1);
        Assert.AreEqual(new SheetArea("Data", Area.Parse(expectedArea).ShiftRows(1)).ToString(), GetSource(pt));
    }

    [Test]
    public void Source_area_stays_after_delete_of_all_rows_of_a_table_and_a_range()
    {
        using var wb = CreateWorkbook(out var pt);
        var data = wb.Worksheet("Data");
        var table = data.Range("A2:E5").CreateTable();
        table.ShowHeaderRow = false;

        // The source has the rows 1 to 4, and the table has the rows 3 to 5.
        table.DataRange.Rows().Delete();

        Assert.AreEqual("Data!A1:E2", GetSource(pt));
    }

    [Test]
    public void Delete_of_rows_in_several_sheets_changes_each_source_and_pivot_table()
    {
        using var wb = CreateWorkbook(out var pt);
        var data = wb.Worksheet("Data");
        var other = wb.AddWorksheet("Other");
        var otherTable = other.PivotTables.Add("other", other.Cell("A9"), other.Cell("A1").InsertData(new object[] { ("X", "Y"), (1, 2), (3, 4) }));
        pt.Worksheet.Cell("A1").Value = "text";

        wb.FindRows(row => row.RowNumber() <= 3 && !row.IsEmpty()).Delete();

        Assert.AreEqual("Data!A1:E1", GetSource(pt));
        Assert.AreEqual("Other!A1:B3", GetSource(otherTable));
        Assert.AreEqual("A4", pt.TargetCell.Address.ToString());
        Assert.AreEqual("A6", otherTable.TargetCell.Address.ToString());
        Assert.AreEqual("Rome", data.Cell("A1").Value);
    }

    [Test]
    public void Nested_deletes_change_source_after_the_last_scope()
    {
        using var wb = CreateWorkbook(out var pt);
        var data = (XLWorksheet)wb.Worksheet("Data");
        var parts = new[] { (XLRangeBase)data.Row(1) };

        // The exception ends the scopes. A second end of a scope has no effect.
        Assert.Throws<InvalidOperationException>(() =>
        {
            using var outer = XLDeleteCollector.Begin(parts);
            data.Row(4).Delete();
            using (var inner = XLDeleteCollector.Begin(parts))
            {
                data.Rows(2, 3).Delete();
                inner.Dispose();
            }

            Assert.AreEqual("Data!A1:E4", GetSource(pt));
            throw new InvalidOperationException();
        });

        Assert.AreEqual("Data!A1:E1", GetSource(pt));
        data.Row(1).InsertRowsAbove(1);
        data.Row(1).Delete();
        Assert.AreEqual("Data!A1:E1", GetSource(pt));
    }

    [Test]
    public void Source_area_uses_new_name_of_sheet()
    {
        using var wb = CreateWorkbook(out var pt);

        wb.Worksheet("P").Name = "Pivot";
        wb.Worksheet("Data").Name = "New data";

        Assert.AreEqual("New data!A1:E4", GetSource(pt));
        Assert.DoesNotThrow(() => pt.PivotCache.Refresh());
        using var loaded = SaveAndLoad(wb);
        Assert.AreEqual("New data!A1:E4", GetSource(loaded.Worksheet("Pivot").PivotTables.Single()));
    }

    [Test]
    public void Table_source_uses_new_name_of_table()
    {
        using var wb = new XLWorkbook();
        var table = AddData(wb).CreateTable("Sales");
        var ws = wb.AddWorksheet("P");
        var pt = ws.PivotTables.Add("pt", ws.Cell("A5"), table);

        table.Name = "Orders";

        Assert.AreEqual("Orders", GetSource(pt));
        Assert.DoesNotThrow(() => pt.PivotCache.Refresh());
        Assert.AreSame(pt.PivotCache, ws.PivotTables.Add("pt2", ws.Cell("H5"), table).PivotCache);
    }

    [TestCase("Data", "Orders")]
    [TestCase("Data2", "Sales")]
    public void Table_source_ignores_new_name_of_another_table_with_same_name(string renamedSheet, string expectedSource)
    {
        using var wb = new XLWorkbook();
        var table = AddData(wb).CreateTable("Sales");
        var ws = wb.AddWorksheet("P");
        var pt = ws.PivotTables.Add("pt", ws.Cell("A5"), table);

        // The API gives each table a unique name, but a file can have two tables with the same name.
        ((XLTable)table).CopyTo((XLWorksheet)wb.AddWorksheet("Data2"), copyData: true, "Sales");
        Assert.AreEqual("Sales", wb.Worksheet("Data2").Tables.Single().Name);

        wb.Worksheet(renamedSheet).Tables.Single().Name = "Orders";

        Assert.AreEqual(expectedSource, GetSource(pt));
    }

    [Test]
    public void Consolidation_source_changes_only_local_ranges()
    {
        using var wb = new XLWorkbook();
        var ws = AddData(wb).Worksheet;
        ws.Range("G1:H3").CreateTable("Sales");
        var area = new SheetArea("Data", Area.Parse("A1:E4"));
        var cache = wb.PivotCachesInternal.Add(new XLPivotSourceConsolidation
        {
            RangeSets = new XLPivotCacheSourceConsolidationRangeSet[]
            {
                new() { Area = area, Indexes = new uint?[] { 1 } },
                new() { Area = area, RelId = "rId1" },
                new() { Area = new SheetArea("Other", area.Area) },
                new() { TableOrName = "Sales", Indexes = new uint?[] { 2 } },
                new() { TableOrName = "Sales", RelId = "rId1" },
            },
        });
        wb.PivotCachesInternal.Add(new XLPivotSourceScenario());

        ws.Row(1).InsertRowsAbove(1);
        ws.Name = "Moved";
        ws.Tables.Single().Name = "Orders";

        var rangeSets = ((XLPivotSourceConsolidation)cache.Source).RangeSets;
        CollectionAssert.AreEqual(new[] { "Moved!A2:E5", "Data!A1:E4", "Other!A1:E4", null, null }, rangeSets.Select(r => r.Area?.ToString()));
        CollectionAssert.AreEqual(new[] { null, null, null, "Orders", "Sales" }, rangeSets.Select(r => r.TableOrName));
        CollectionAssert.AreEqual(new uint?[] { 1, 2 }, rangeSets.SelectMany(r => r.Indexes));
    }

    #endregion

    #region Copy to another workbook

    [TestCase(false, "rId2", "rId1")]
    [TestCase(false, "rId1", "rId2")]
    [TestCase(true, "rId2", "rId1")]
    [Issue("226")]
    public void Copy_keeps_the_relationship_to_an_external_workbook(bool isConsolidation, string relId, string recordsRelId)
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\PivotTable\Sources\PivotTable-AllSources-input.xlsx"));
        using var wb = new XLWorkbook(stream);
        var pt = wb.Worksheet("External Workbook - PT").PivotTables.Single();
        var cache = (XLPivotCache)pt.PivotCache;
        var relationship = cache.ExternalRelationships.Single();
        Assert.AreEqual("rId2", relationship.Id);

        // The first relationship of a file can also be the one to the workbook. Two ranges can use the same workbook.
        cache.ExternalRelationships = [(relId, relationship.Type, relationship.Uri)];
        var area = new SheetArea("Data", new Area(1, 1, 3, 2));
        cache.Source = !isConsolidation
            ? new XLPivotSourceExternalWorkbook(relId, area)
            : new XLPivotSourceConsolidation
            {
                AutoPage = false,
                Pages = [],
                RangeSets =
                [
                    new XLPivotCacheSourceConsolidationRangeSet { RelId = relId, Area = area },
                    new XLPivotCacheSourceConsolidationRangeSet { RelId = relId, TableOrName = "Table" },
                ]
            };

        using var target = new XLWorkbook();
        pt.CopyTo(target.AddWorksheet().Cell("B5"));

        using var ms = Save(target);
        AssertRelationships(ms);

        // A save to a different file and a save to the same file keep the relationship.
        using var loaded = new XLWorkbook(ms);
        using var second = Save(loaded);
        AssertRelationships(second);

        void AssertRelationships(MemoryStream file)
        {
            using var package = SpreadsheetDocument.Open(file, false);
            var part = package.WorkbookPart!.PivotTableCacheDefinitionParts.Single();
            var external = part.ExternalRelationships.Single();
            Assert.AreEqual(relId, external.Id);
            Assert.AreEqual(relationship.Type, external.RelationshipType);
            Assert.AreEqual("PivotTable-AllSources-external-data.xlsx", external.Uri.ToString());
            Assert.AreEqual(recordsRelId, part.GetIdOfPart(part.PivotTableCacheRecordsPart!));
            Assert.AreEqual(recordsRelId, part.PivotCacheDefinition!.Id!.Value);
        }
    }

    [Test]
    public void Save_of_sheet_copy_in_another_workbook_does_not_change_first_workbook()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.PivotCache.SetSaveSourceData(false).SetItemsToRetainPerField(XLItemsToRetain.Max);
        pt.Worksheet.PivotTables.Add("same cache", pt.Worksheet.Cell("H5"), pt.PivotCache);
        using var other = new XLWorkbook();

        var sheet = pt.Worksheet.CopyTo(other, "X");

        var copies = sheet.PivotTables.ToList();
        Assert.AreEqual(2, copies.Count);
        Assert.AreNotSame(pt.PivotCache, copies[0].PivotCache);
        Assert.AreSame(copies[0].PivotCache, copies[1].PivotCache);
        Assert.AreSame(copies[0].PivotCache, other.PivotCaches.Single());
        Assert.False(copies[0].PivotCache.SaveSourceData);
        Assert.AreEqual(XLItemsToRetain.Max, copies[0].PivotCache.ItemsToRetainPerField);

        using var loadedCopy = SaveAndLoad(other);
        using var loaded = SaveAndLoad(wb);
        foreach (var ws in new[] { loadedCopy.Worksheet("X"), loaded.Worksheet("P") })
        {
            var cache = (XLPivotCache)ws.PivotTables.First().PivotCache;
            Assert.AreEqual(3, cache.RecordCount);
            CollectionAssert.AreEqual(new XLCellValue[] { "Rome", "Oslo", "Rome" }, cache.GetFieldValues(0).GetCellValues());
            CollectionAssert.AreEqual(new XLCellValue[] { 1, 2, 3 }, cache.GetFieldValues(3).GetCellValues());
        }
    }

    [Test]
    public void Refresh_uses_data_of_own_workbook()
    {
        using var wb = CreateWorkbook(out var pt);
        using var other = new XLWorkbook();
        wb.Worksheet("Data").CopyTo(other);
        var copy = pt.Worksheet.CopyTo(other).PivotTables.Single();

        other.Worksheet("Data").Cell("A2").Value = "Paris";
        copy.PivotCache.Refresh();

        Assert.AreEqual((XLCellValue)"Paris", ((XLPivotCache)copy.PivotCache).GetFieldValues(0).GetCellValues().First());
        Assert.AreEqual((XLCellValue)"Rome", ((XLPivotCache)pt.PivotCache).GetFieldValues(0).GetCellValues().First());
        CollectionAssert.AreEqual(new XLCellValue[] { "Rome", "Oslo" }, ((XLPivotCache)pt.PivotCache).GetFieldSharedItems(0).GetCellValues());
    }

    [Test]
    public void Pivot_table_uses_copy_of_cache_from_another_workbook()
    {
        using var wb = CreateWorkbook(out var pt);
        using var other = new XLWorkbook();
        var ws = other.AddWorksheet();

        var added = ws.PivotTables.Add("added", ws.Cell("A1"), pt.PivotCache);
        Assert.AreNotSame(pt.PivotCache, added.PivotCache);

        added.PivotCache = pt.PivotCache;
        Assert.AreNotSame(pt.PivotCache, added.PivotCache);
        Assert.Contains(added.PivotCache, other.PivotCaches.ToList());
        CollectionAssert.AreEqual(pt.PivotCache.FieldNames, added.PivotCache.FieldNames);
    }

    [Test]
    public void Copy_keeps_several_values()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.Values.Add("Price");

        var copy = pt.CopyTo(pt.Worksheet.Cell("H5"));

        CollectionAssert.AreEqual(new[] { "Amount", "Price" }, copy.Values.Select(v => v.SourceName));
        CollectionAssert.AreEqual(new[] { ValuesField }, copy.ColumnLabels.Select(v => v.SourceName));
    }

    #endregion

    #region Collapsed

    [Test]
    public void SetCollapsed_uses_value()
    {
        using var wb = CreateWorkbook(out var pt);
        var field = pt.RowLabels.Get("City");

        Assert.True(field.SetCollapsed(true).Collapsed);
        Assert.False(field.SetCollapsed(false).Collapsed);
    }

    [TestCase(true)]
    [TestCase(false)]
    public void Copy_keeps_collapsed_state(bool collapsed)
    {
        using var wb = CreateWorkbook(out var pt);
        pt.RowLabels.Get("City").SetCollapsed(collapsed);

        var copy = pt.CopyTo(pt.Worksheet.Cell("H5"));

        Assert.AreEqual(collapsed, copy.RowLabels.Get("City").Collapsed);
    }

    #endregion

    #region Place in the sheet

    [Test]
    public void Pivot_table_moves_with_cells()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        var ws = pt.Worksheet;

        ws.Row(5).InsertRowsAbove(3);
        Assert.AreEqual("A8", pt.TargetCell.Address.ToString());

        ws.Range("A1:C2").InsertRowsAbove(1);
        Assert.AreEqual("A9", pt.TargetCell.Address.ToString());

        ws.Column(1).InsertColumnsBefore(4);
        Assert.AreEqual("E9", pt.TargetCell.Address.ToString());

        ws.Rows(2, 4).Delete();
        Assert.AreEqual("E6", pt.TargetCell.Address.ToString());

        ws.Columns("B:C").Delete();
        Assert.AreEqual("C6", pt.TargetCell.Address.ToString());

        // The delete of the first cells of the pivot table moves it only to the first deleted cell.
        ws.Rows(5, 7).Delete();
        ws.Columns("B:D").Delete();
        Assert.AreEqual("B5", pt.TargetCell.Address.ToString());

        using var loaded = SaveAndLoad(wb);
        Assert.AreEqual("B5", loaded.Worksheet("P").PivotTables.Single().TargetCell.Address.ToString());
    }

    [Test]
    public void Conditional_format_of_pivot_table_moves_with_it()
    {
        using var wb = CreateWorkbook(out var pt);
        const string formula = "D6+SUM($D$6:$E$8)+P!D6>A6+$A$1+SUM(D6:D99)+SUM(D:D)+Data!D6";
        var format = AddConditionalFormat(pt, "C5:E8", "D6:E8", formula);
        var ws = pt.Worksheet;

        // The references to cells of the pivot table move with it. The other references change as in a cell.
        ws.Row(3).InsertRowsAbove(2);
        AssertFormat(format, "D8:E10", "D8+SUM($D$8:$E$10)+P!D8>A8+$A$1+SUM(D8:D101)+SUM(D:D)+Data!D6");
        ws.Column("B").InsertColumnsBefore(1);
        AssertFormat(format, "E8:F10", "E8+SUM($E$8:$F$10)+P!E8>A8+$A$1+SUM(E8:E101)+SUM(E:E)+Data!D6");
        ws.Rows(2, 3).Delete();
        AssertFormat(format, "E6:F8", "E6+SUM($E$6:$F$8)+P!E6>A6+$A$1+SUM(E6:E99)+SUM(E:E)+Data!D6");
        ws.Column("B").Delete();
        AssertFormat(format, "D6:E8", formula);
    }

    [Test]
    [Issue("240")]
    public void Spill_of_a_deleted_cell_keeps_the_intersection_operator_in_a_conditional_format()
    {
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "C5:E8", "D6:E8", "SUM($A$1# Area)");

        pt.Worksheet.Row(1).Delete();

        AssertFormat(format, "D5:E7", "SUM(#REF! Area)");
    }

    // The formula is B11>$H$1+I11+Data!A1, and the area is B11:F20. The pivot table stays in A10:F20.
    [TestCase("H1:H1048576", true, false, "B11>$I$1+J11+Data!A1")]
    [TestCase("H1:J2", true, true, "B11>$H$3+I13+Data!A1")]
    [TestCase("G1:G1048576", false, false, "B11>$G$1+H11+Data!A1")]
    [TestCase("H1:H1", false, true, "B11>#REF!+I11+Data!A1")]
    [TestCase("C15:C15", true, true, "B11>$H$1+I11+Data!A1")]
    // As for a format of a sheet, the first cell of the format gives the formula of all cells.
    [TestCase("I11:I11", true, false, "B11>$H$1+J11+Data!A1")]
    [TestCase("I11:I11", false, false, "B11>$H$1+#REF!+Data!A1")]
    [TestCase("I12:I12", true, false, "B11>$H$1+I11+Data!A1")]
    [Issue("226")]
    public void Formula_of_conditional_format_follows_cells_outside_of_pivot_table(string area, bool isInsert, bool movesRows, string expected)
    {
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "A10:F20", "B11:F20", "B11>$H$1+I11+Data!A1");
        var range = pt.Worksheet.Range(area);

        if (isInsert && movesRows)
            range.InsertRowsAbove(range.RowCount());
        else if (isInsert)
            range.InsertColumnsBefore(range.ColumnCount());
        else
            range.Delete(movesRows ? XLShiftDeletedCells.ShiftCellsUp : XLShiftDeletedCells.ShiftCellsLeft);

        Assert.AreEqual("A10:F20", ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, "B11:F20", expected);
    }

    // The insert or the delete does not move the first cell of the format as the pivot table. So H11 keeps its distance to
    // the cell of the formula. The other parts follow the cells.
    [TestCase("11:11", false, "A10:F20", "B11:F20", "B11>H11+B$5+$H$29")]
    [TestCase("9:11", false, "A9:F19", "B10:F19", "B10>H10+B$5+$H$27")]
    [TestCase("30:30", false, "A10:F20", "B11:F20", "B11>H11+B$5+#REF!")]
    [TestCase("11:30", false, "A10:F20", "B11:F20", "B11>H11+B$5+#REF!")]
    [TestCase("11:11", true, "A10:F20", "B11:F20", "B11>H11+B$5+$H$31")]
    [TestCase("4:4", true, "A11:F21", "B12:F21", "B12>H12+B$6+$H$31")]
    [TestCase("B:B", false, "A10:F20", "B11:F20", "B11>H11+B$5+$G$30")]
    [TestCase("B:B", true, "A10:F20", "B11:F20", "B11>H11+B$5+$I$30")]
    [TestCase("C:C", false, "A10:F20", "B11:F20", "B11>G11+B$5+$G$30")]
    [Issue("226")]
    public void Conditional_format_stays_correct_after_a_change_of_its_first_cell(string rowsOrColumns, bool isInsert, string tableArea, string formatArea, string expected)
    {
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "A10:F20", "B11:F20", "B11>H11+B$5+$H$30");
        var ws = pt.Worksheet;
        if (char.IsDigit(rowsOrColumns[0]))
        {
            if (isInsert)
                ws.Rows(rowsOrColumns).First().InsertRowsAbove(1);
            else
                ws.Rows(rowsOrColumns).Delete();
        }
        else
        {
            if (isInsert)
                ws.Columns(rowsOrColumns).First().InsertColumnsBefore(1);
            else
                ws.Columns(rowsOrColumns).Delete();
        }

        Assert.AreEqual(tableArea, ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, formatArea, expected);
    }

    [TestCase("11:30", "B11>H$30", "B11>#REF!")]
    [TestCase("11:30", "B11>$H30", "B11>$H30")]
    [TestCase("11:30", "B11>SUM(H11:H$30)", "B11>SUM(H11:H$30)")]
    [TestCase("B:H", "B11>$H30", "B11>#REF!")]
    [TestCase("B:H", "B11>H$30", "B11>H$30")]
    [TestCase("1:1", "B11>SUM($H$1#)", "B10>SUM(#REF!)")]
    [Issue("226")]
    public void Absolute_reference_to_a_deleted_cell_is_an_error(string rowsOrColumns, string formula, string expected)
    {
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "A10:F20", "B11:F20", formula);

        if (char.IsDigit(rowsOrColumns[0]))
            pt.Worksheet.Rows(rowsOrColumns).Delete();
        else
            pt.Worksheet.Columns(rowsOrColumns).Delete();

        Assert.AreEqual(expected, format.Values.Single().Value.Value);
    }

    [Test]
    [Issue("226")]
    public void Reference_outside_of_the_sheet_keeps_its_cell()
    {
        // The new distance would give the row 0 and the column 0.
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "D10:H20", "E11:H20", "E11>J1+Data!J1+A15");

        pt.Worksheet.Rows(9, 11).Delete();
        AssertFormat(format, "E10:H19", "E10>J1+Data!J1+A14");

        pt.Worksheet.Columns("C:E").Delete();
        AssertFormat(format, "D10:G19", "D10>I1+Data!J1+A14");
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("226")]
    public void Conditional_format_beside_the_pivot_table_stays(bool isShared)
    {
        // The offset of the pivot table is larger than the row of the format.
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "A5:C10", "B6:C10", "B6>$H$60+H6");
        if (isShared)
        {
            var other = (XLPivotTable)pt.Worksheet.PivotTables.Add("other", pt.Worksheet.Cell("A60"), pt.PivotCache);
            other.Area = Area.Parse("A60:B70");
            other.AddConditionalFormat(new XLPivotConditionalFormat(format));
        }
        else
        {
            ((XLPivotTable)pt).Area = Area.Parse("A60:C65");
        }

        pt.Worksheet.Rows(20, 50).Delete();

        AssertFormat(format, "B6:C10", "B6>$H$29+H6");
        Assert.AreEqual("A29", pt.Worksheet.PivotTables.Last().TargetCell.Address.ToString());
    }

    [Test]
    [Issue("226")]
    public void Insert_changes_a_shared_conditional_format_one_time()
    {
        // The insert moves only the second pivot table.
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "A10:B20", "B31:B40", "B31>A31+$H$50");
        var other = (XLPivotTable)pt.Worksheet.PivotTables.Add("other", pt.Worksheet.Cell("A30"), pt.PivotCache);
        other.Area = Area.Parse("A30:B40");
        other.AddConditionalFormat(new XLPivotConditionalFormat(format));

        pt.Worksheet.Row(25).InsertRowsAbove(2);

        AssertFormat(format, "B33:B42", "B33>A33+$H$52");
    }

    [Test]
    [Issue("444")]
    public void Refresh_moves_a_shared_conditional_format_one_time()
    {
        using var wb = CreateWorkbook(out var pt);
        var other = (XLPivotTable)pt.Worksheet.PivotTables.Add("other", pt.Worksheet.Cell("J8"), pt.PivotCache);
        pt.ReportFilters.Add("Color");
        other.ReportFilters.Add("Color");
        var format = AddConditionalFormat(pt, "D10:F20", "E11:F20", "E11>$D$10+A11+$A$1");
        other.Area = Area.Parse("J10:K20");
        other.AddConditionalFormat(new XLPivotConditionalFormat(format));

        // The new source has no column for the filters, so each pivot table moves two rows up.
        wb.Worksheet("Data").Cell("C1").Value = "New name";
        pt.PivotCache.Refresh();

        Assert.AreEqual("D8:F18", ((XLPivotTable)pt).Area.ToString());
        Assert.AreEqual("J8:K18", other.Area.ToString());
        AssertFormat(format, "E9:F18", "E9>$D$8+A9+$A$1");
    }

    [Test]
    [Issue("444")]
    public void Reference_of_a_conditional_format_moves_with_the_cells_of_the_pivot_table()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        var format = AddConditionalFormat(pt, "D10:F20", "E11:F20", "E11>$D$10+$E$8+$A$1");

        // The filter moves with the pivot table.
        pt.TargetCell = pt.Worksheet.Cell("B3");
        AssertFormat(format, "C6:D15", "C6>$B$5+$C$3+$A$1");

        // The first filter stays, and the pivot table moves one row down.
        pt.ReportFilters.Add("Kind");
        AssertFormat(format, "C7:D16", "C7>$B$6+$C$3+$A$1");
    }

    [Test]
    [Issue("444")]
    public void Conditional_format_moves_after_a_change_of_the_filter_layout()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        pt.ReportFilters.Add("Kind");
        var format = AddConditionalFormat(pt, "D10:F20", "E11:F20", "E11>$D$10+$A$1");

        // The two filters are in one row, so the pivot table moves one row up.
        pt.FilterAreaOrder = XLFilterAreaOrder.OverThenDown;

        Assert.AreEqual("D9:F19", ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, "E10:F19", "E10>$D$9+$A$1");
    }

    [Test]
    [Issue("444")]
    public void Conditional_format_moves_after_a_new_cache_without_the_field_of_the_filter()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        var format = AddConditionalFormat(pt, "D10:F20", "E11:F20", "E11>$D$10+$A$1");

        pt.PivotCache = wb.PivotCaches.Add(wb.Worksheet("Data").Range("A1:B4"));

        Assert.AreEqual("D8:F18", ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, "E9:F18", "E9>$D$8+$A$1");
    }

    [Test]
    [Issue("444")]
    public void Refresh_keeps_a_conditional_format_in_the_first_row()
    {
        // The refresh removes the filter and adds it again. A move of two rows up clips the area of the format.
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        var format = AddConditionalFormat(pt, "D3:F13", "D1:F5", "D1>$A$1");

        pt.PivotCache.Refresh();

        Assert.AreEqual("D3:F13", ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, "D1:F5", "D1>$A$1");
    }

    [TestCase("insert cells above some columns")]
    [TestCase("insert a row in the table")]
    [TestCase("delete a row in the table")]
    [TestCase("delete a column in the table")]
    public void Conditional_format_of_pivot_table_stays_with_it(string change)
    {
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "A10:F20", "B11:F20", "B11>100");
        var ws = pt.Worksheet;

        if (change == "insert cells above some columns")
            ws.Range("A1:D1").InsertRowsAbove(2);
        else if (change == "insert a row in the table")
            ws.Row(11).InsertRowsAbove(1);
        else if (change == "delete a row in the table")
            ws.Row(11).Delete();
        else
            ws.Column("B").Delete();

        Assert.AreEqual("A10:F20", ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, "B11:F20", "B11>100");
    }

    [Test]
    public void Conditional_format_moves_by_same_offset_as_pivot_table()
    {
        // The delete removes one row above the pivot table and two rows of the pivot table.
        using var wb = CreateWorkbook(out var pt);
        var format = AddConditionalFormat(pt, "C6:E9", "D8:E9", "D8>A8");

        pt.Worksheet.Rows(5, 7).Delete();

        Assert.AreEqual("C5:E8", ((XLPivotTable)pt).Area.ToString());
        AssertFormat(format, "D7:E8", "D7>A7");
    }

    [Test]
    public void Pivot_table_stays_when_not_all_cells_move()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        ((XLPivotTable)pt).Area = Area.Parse("C7:E10");
        var ws = pt.Worksheet;

        // Below, to the right, or in the middle of the pivot table.
        ws.Row(6).InsertRowsAbove(1);
        ws.Row(11).InsertRowsAbove(1);
        ws.Column("F").InsertColumnsBefore(1);
        ws.Column("D").InsertColumnsBefore(1);
        ws.Row(8).Delete();
        ws.Column("D").Delete();

        // Only a part of the columns or the rows.
        ws.Range("D1:H1").InsertRowsAbove(1);
        ws.Range("A8:A9").InsertColumnsBefore(1);
        ws.Range("D1:H1").Delete(XLShiftDeletedCells.ShiftCellsUp);
        ws.Range("A8:A9").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        // Out of the sheet.
        var sheet = (XLWorksheet)ws;
        ((ISheetListener)sheet.PivotTables).OnInsertAreaAndShiftDown(sheet, new Area(1, 1, XLHelper.MaxRowNumber - 9, XLHelper.MaxColumnNumber));
        ((ISheetListener)sheet.PivotTables).OnInsertAreaAndShiftRight(sheet, new Area(1, 1, XLHelper.MaxRowNumber, XLHelper.MaxColumnNumber - 4));

        Assert.AreEqual("C7:E10", ((XLPivotTable)pt).Area.ToString());
        Assert.AreEqual("C5", pt.TargetCell.Address.ToString());
    }

    // The second pivot table would be on top of the first one.
    [TestCase("rows 5:19", "A5:B8 A20:B23 A40:B43", "A5:B8 A20:B23 A25:B28")]
    [TestCase("rows 5:39", "A5:B8 A20:B23 A40:B43", "A5:B8 A20:B23 A40:B43")]
    [TestCase("rows of the range A5:B19", "A5:B8 A20:B23 D20:E23", "A5:B8 A20:B23 D20:E23")]
    [TestCase("columns C:G", "C1:D4 H1:I4 M1:N4", "C1:D4 H1:I4 M1:N4")]
    [TestCase("columns B:G", "C1:D4 H1:I4 A9:Z12", "C1:D4 H1:I4 A9:Z12")]

    // The third pivot table stays, because the second one stays.
    [TestCase("rows 5:19", "A5:B8 A20:B23 A38:B38", "A5:B8 A20:B23 A38:B38")]

    // An insert moves only the first pivot table.
    [TestCase("insert A1:B3", "A5:B8 A10:C13 A20:B23", "A5:B8 A10:C13 A23:B26")]
    [TestCase("insert A1:B1", "A5:B8 A10:C13 A20:B23", "A6:B9 A10:C13 A21:B24")]
    public void Pivot_table_does_not_move_on_top_of_a_different_one(string change, string areas, string expectedAreas)
    {
        // The order of the pivot tables has no effect.
        foreach (var order in new[] { new[] { 0, 1, 2 }, new[] { 2, 1, 0 }, new[] { 1, 2, 0 } })
        {
            using var created = CreateWorkbook(out var pt);
            var createdSheet = created.Worksheet("P");
            createdSheet.PivotTables.DeleteAll();
            var parsedAreas = areas.Split(' ').Select(Area.Parse).ToArray();
            foreach (var i in order)
            {
                var pivotTable = (XLPivotTable)createdSheet.PivotTables.Add($"pt{i}", createdSheet.Cell("A1"), pt.PivotCache);
                pivotTable.Area = parsedAreas[i];
            }

            using var wb = SaveAndLoad(created);
            var ws = wb.Worksheet("P");
            var area = change.Split(' ').Last();
            if (change.StartsWith("insert"))
                ws.Range(area).InsertRowsAbove(ws.Range(area).RowCount());
            else if (change.StartsWith("rows of the range"))
                ws.Range(area).Rows().Delete();
            else if (change.StartsWith("rows"))
                ws.Rows(area).Delete();
            else
                ws.Columns(area).Delete();

            var actualAreas = ws.PivotTables.Cast<XLPivotTable>().OrderBy(p => p.Name).Select(p => p.Area.ToString());
            Assert.AreEqual(expectedAreas, string.Join(" ", actualAreas));
        }
    }

    [Test]
    public void Pivot_table_does_not_move_on_top_of_the_filters_of_a_different_one()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ReportFilters.Add("Color");
        pt.ReportFilters.Add("Kind");
        ((XLPivotTable)pt).Area = Area.Parse("A20:B25");
        var first = (XLPivotTable)pt.Worksheet.PivotTables.Add("first", pt.Worksheet.Cell("A1"), pt.PivotCache);
        first.Area = Area.Parse("A2:B8");

        // The filters and the blank row have the rows 17 to 19.
        pt.Worksheet.Rows(3, 11).Delete();
        Assert.AreEqual("A20:B25", ((XLPivotTable)pt).Area.ToString());

        pt.Worksheet.Rows(9, 16).Delete();
        Assert.AreEqual("A12:B17", ((XLPivotTable)pt).Area.ToString());
        Assert.AreEqual("A2:B8", first.Area.ToString());
    }

    [Test]
    public void Pivot_tables_that_already_overlap_move_together()
    {
        using var wb = CreateWorkbook(out var pt);
        ((XLPivotTable)pt).Area = Area.Parse("A5:B8");
        var second = (XLPivotTable)pt.Worksheet.PivotTables.Add("second", pt.Worksheet.Cell("A1"), pt.PivotCache);
        second.Area = Area.Parse("B7:C9");

        pt.Worksheet.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("A6:B9", ((XLPivotTable)pt).Area.ToString());
        Assert.AreEqual("B8:C10", second.Area.ToString());
    }

    #endregion

    #region Save

    [Test]
    public void Source_texts_with_special_characters_are_kept()
    {
        const string header = "City\u000B\n_x0041_";
        const string value = "Ro\u000Bme\r\n_x0041_";
        using var wb = new XLWorkbook();
        var data = AddData(wb);
        data.Cell(1, 1).Value = header;
        data.Cell(2, 1).Value = value;
        var ws = wb.AddWorksheet("P");
        var pt = ws.PivotTables.Add("pt", ws.Cell("A5"), data);
        pt.RowLabels.Add(header);
        pt.Values.Add(header).SetSummaryFormula(XLPivotSummary.Count);

        using var loaded = SaveAndLoad(wb);

        var loadedTable = loaded.Worksheet("P").PivotTables.Single();
        var cache = (XLPivotCache)loadedTable.PivotCache;
        Assert.AreEqual(header, cache.FieldNames[0]);
        Assert.AreEqual((XLCellValue)value, cache.GetFieldValues(0).GetCellValues().First());
        Assert.AreEqual((XLCellValue)value, cache.GetFieldSharedItems(0).GetCellValues().First());
        Assert.AreEqual(header, loadedTable.RowLabels.Single().CustomName);
        Assert.AreEqual(header, loadedTable.Values.Single().CustomName);

        cache.Refresh();
        Assert.AreEqual(header, loadedTable.RowLabels.Single().SourceName);
    }

    [TestCase("n/a", "1", "n/a")]
    [TestCase("", "1", null)]
    [TestCase(null, null, null)]
    public void Error_replacement_is_shown_when_it_is_set(string replacement, string expectedShowError, string expectedCaption)
    {
        using var wb = CreateWorkbook(out var pt);

        pt.SetErrorValueReplacement("other").SetErrorValueReplacement(replacement);

        var definition = GetPivotTableDefinition(wb);
        Assert.AreEqual(expectedShowError, definition.Attribute("showError")?.Value);
        Assert.AreEqual(expectedCaption, definition.Attribute("errorCaption")?.Value);
    }

    [Test]
    public void Copy_keeps_error_replacement_that_is_not_shown()
    {
        using var wb = CreateWorkbook(out var pt);
        pt.ErrorValueReplacement = "n/a";
        ((XLPivotTable)pt).ShowError = false;

        var copy = (XLPivotTable)pt.CopyTo(pt.Worksheet.Cell("H5"));

        Assert.AreEqual("n/a", copy.ErrorValueReplacement);
        Assert.False(copy.ShowError);
    }

    #endregion

    [Test]
    public void Refresh_throws_if_the_source_table_has_only_its_totals_row()
    {
        using var wb = new XLWorkbook();
        var table = AddData(wb).CreateTable("T");
        table.ShowTotalsRow = true;
        var pt = wb.AddWorksheet("P").PivotTables.Add("pt", wb.Worksheet("P").Cell("A5"), table);
        table.ShowHeaderRow = false;
        table.DataRange.Rows().Delete();
        Assert.AreEqual(1, table.RowCount());

        Assert.Throws<InvalidReferenceException>(() => pt.PivotCache.Refresh());
    }

    [TestCase(false, "New")]
    [TestCase(true, "Source")]
    public void Source_with_a_defined_name_of_the_workbook_gets_its_new_name(bool isSheetName, string expected)
    {
        using var wb = CreateWorkbook(out var pt);
        wb.DefinedNames.Add("Source", "Data!$A$1:$E$5");
        wb.Worksheet("Data").DefinedNames.Add("Source", "Data!$A$1");
        ((XLPivotCache)pt.PivotCache).Source = new XLPivotSourceReference("Source");

        var names = isSheetName ? wb.Worksheet("Data").DefinedNames : wb.DefinedNames;
        names.DefinedName("Source").Name = "New";

        Assert.AreEqual(expected, GetSource(pt));
    }

    [TestCase("A1:E1048576", true)]
    [TestCase("A1:XFD4", false)]
    public void Source_of_entire_lines_stays_the_same_after_a_shift_of_these_lines(string source, bool isColumns)
    {
        using var wb = CreateWorkbook(out var pt);
        ((XLPivotCache)pt.PivotCache).Source = new XLPivotSourceReference(new SheetArea("Data", Area.Parse(source)));
        var before = GetSource(pt);
        var data = wb.Worksheet("Data");

        if (isColumns)
        {
            data.Row(5).Delete();
            data.Row(1).InsertRowsAbove(1);
        }
        else
        {
            data.Column(6).Delete();
            data.Column(1).InsertColumnsBefore(1);
        }

        Assert.AreEqual(before, GetSource(pt));
    }

    private static XLWorkbook CreateWorkbook(out IXLPivotTable pivotTable)
    {
        var wb = new XLWorkbook();
        var data = AddData(wb);
        var ws = wb.AddWorksheet("P");
        pivotTable = ws.PivotTables.Add("pt", ws.Cell("A5"), data);
        pivotTable.RowLabels.Add("City");
        pivotTable.Values.Add("Amount");
        return wb;
    }

    private static XLConditionalFormat AddConditionalFormat(IXLPivotTable pivotTable, string tableArea, string formatArea, string formula)
    {
        var table = (XLPivotTable)pivotTable;
        table.Area = Area.Parse(tableArea);
        var format = new XLConditionalFormat((XLWorksheet)pivotTable.Worksheet, new XLAreaList(Area.Parse(formatArea)));
        format.WhenIsTrue(formula);
        table.AddConditionalFormat(new XLPivotConditionalFormat(format));
        return format;
    }

    private static void AssertFormat(XLConditionalFormat format, string areas, string formula)
    {
        Assert.AreEqual(areas, format.Areas.ToSpaceList());
        Assert.AreEqual(formula, format.Values.Single().Value.Value);
    }

    private static IXLRange AddData(XLWorkbook wb)
    {
        return wb.AddWorksheet("Data").Cell("A1").InsertData(new object[]
        {
            ("City", "Kind", "Color", "Amount", "Price"),
            ("Rome", "x", "red", 1, 10),
            ("Oslo", "y", "blue", 2, 20),
            ("Rome", "z", "red", 3, 30),
        });
    }

    private static XLPivotTableField GetField(IXLPivotTable pivotTable, string sourceName)
    {
        ((XLPivotCache)pivotTable.PivotCache).TryGetFieldIndex(sourceName, out var index);
        return ((XLPivotTable)pivotTable).PivotFields[index];
    }

    private static string GetSource(IXLPivotTable pivotTable)
    {
        var source = (XLPivotSourceReference)((XLPivotCache)pivotTable.PivotCache).Source;
        return source.Name ?? source.Area.ToString();
    }

    private static XElement GetPivotTableDefinition(XLWorkbook wb)
    {
        using var ms = Save(wb);
        using var package = SpreadsheetDocument.Open(ms, false);
        using var stream = package.WorkbookPart!.WorksheetParts.SelectMany(p => p.PivotTableParts).Single().GetStream();
        return XDocument.Load(stream).Element(Main + "pivotTableDefinition");
    }

    private static MemoryStream Save(XLWorkbook wb)
    {
        var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        ms.Position = 0;
        return ms;
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        // The loaded workbook uses the stream for the next save.
        return new XLWorkbook(Save(wb));
    }
}
