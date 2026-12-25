using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// The formats and the conditional formats of a pivot table refer to fields, items and data fields by index. After a change of the
/// pivot table, a format must have the new indexes of the same objects. Excel repairs a file with a wrong index, so the format must go
/// if one of its objects is gone.
/// </summary>
[TestFixture]
public class PivotTableFormatIndexTests
{
    private const string TablePath = "xl/pivotTables/pivotTable.xml";
    private static readonly XNamespace Main = PackageEditor.Main;

    /// <summary>
    /// The areas of the formats. A name of an object is in braces.
    /// </summary>
    private static readonly string[] Areas =
    [
        "<pivotArea><references><reference field='{a}'><x v='{a:j}'/></reference><reference field='-2'><x v='{V2}'/></reference></references></pivotArea>",
        "<pivotArea><references><reference field='-2'><x v='{V1}'/></reference></references></pivotArea>",
        "<pivotArea dataOnly='0' labelOnly='1'><references><reference field='{d}'/></references></pivotArea>",
        "<pivotArea field='{a}' type='button' axis='axisRow' fieldPosition='0'/>",
        "<pivotArea field='{d}' type='button' axis='axisRow' fieldPosition='1'/>",
        "<pivotArea field='-2' type='button' axis='axisCol' fieldPosition='1'/>",
        "<pivotArea><references><reference field='{e}'><x v='{e:y}'/></reference></references></pivotArea>",
        "<pivotArea><references><reference field='{p}'><x v='{p:p2}'/></reference></references></pivotArea>",
        "<pivotArea field='{p}' type='button' axis='axisPage' fieldPosition='0'/>",
        "<pivotArea grandRow='1'/>",
        "<pivotArea cacheIndex='1'><references><reference field='{a}'><x v='{shared a:j}'/></reference></references></pivotArea>",
        "<pivotArea><references><reference field='{a}' byPosition='1'><x v='2'/></reference></references></pivotArea>",
        "<pivotArea><references><reference field='{a}'><x v='{a:k}'/><x v='{a:l}'/></reference></references></pivotArea>",
        "<pivotArea axis='axisValues' fieldPosition='{V2}'/>",
        "<pivotArea><references><reference field='{a}' defaultSubtotal='1'><x v='{a:j}'/></reference></references></pivotArea>",
        "<pivotArea dataOnly='0' labelOnly='1'><references><reference field='-2'/></references></pivotArea>",
        "<pivotArea axis='axisCol' fieldPosition='1'/>",
    ];

    /// <summary>
    /// The change, and the numbers of the areas that the change removes.
    /// </summary>
    private static readonly TestCaseData[] Changes = new (string Name, Action<IXLPivotTable> Change, int[] Removed)[]
    {
        ("no change", _ => { }, []),
        ("remove of the first data field", pt => pt.Values.Remove("V1"), [2, 6, 16, 17]),
        ("remove of the last data field", pt => pt.Values.Remove("V2"), [1, 6, 14, 16, 17]),
        ("remove of all data fields", pt => pt.Values.Clear(), [1, 2, 6, 14, 16, 17]),
        ("new data field", pt => pt.Values.Add("Free"), []),
        ("new and removed data field", pt =>
        {
            pt.Values.Add("Free");
            pt.Values.Remove("V1");
        }, [2]),
        ("remove of the first row field", pt => pt.RowLabels.Remove("a"), [1, 4, 11, 12, 13, 15]),
        ("remove of the last row field", pt => pt.RowLabels.Remove("d"), [3, 5]),
        ("remove of all row fields", pt => pt.RowLabels.Clear(), [1, 3, 4, 5, 11, 12, 13, 15]),
        ("remove of the first column field", pt => pt.ColumnLabels.Remove("e"), [7]),
        ("remove of all column fields", pt => pt.ColumnLabels.Clear(), [6, 7, 16, 17]),
        ("move of a row field to the columns", pt =>
        {
            pt.RowLabels.Remove("d");
            pt.ColumnLabels.Add("d");
        }, [3, 5]),
        ("move of the values to the rows", pt => pt.RowLabels.Add(XLConstants.PivotTable.ValuesSentinalLabel), [6, 16, 17]),
        ("remove of the filter", pt => pt.ReportFilters.Remove("p"), [8, 9]),
        ("remove of all filters", pt => pt.ReportFilters.Clear(), [8, 9]),
        ("new row field", pt => pt.RowLabels.Add("Free"), []),
        ("new subtotal", pt => pt.RowLabels.Get("a").AddSubtotal(XLSubtotalFunction.Sum), []),
        ("new selected values", pt => pt.ReportFilters.Get("p").AddSelectedValue("p1").AddSelectedValue("p2"), []),
        ("refresh without a change", pt => pt.PivotCache.Refresh(), []),
        ("refresh with a different order", pt =>
        {
            SetData(pt, ["Free", "V2", "V1", "p", "e", "d", "a"], [[9, 6, 3, "p2", "y", "s", "L"], [8, 5, 2, "p2", "y", "r", "k"], [7, 4, 1, "p1", "x", "r", "j"]]);
            pt.PivotCache.Refresh();
        }, []),
        ("refresh without a row", pt =>
        {
            SetData(pt, ["a", "d", "e", "p", "V1", "V2", "Free"], [["n", "s", "y", "p2", 3, 6, 9], ["l", "r", "y", "p2", 2, 5, 8], ["k", "r", "y", "p2", 2, 5, 8]]);
            pt.PivotCache.Refresh();
        }, [1, 11, 15]),
        ("refresh without the first column", pt =>
        {
            SetData(pt, ["x", "d", "e", "p", "V1", "V2", "Free"], [["k", "r", "x", "p1", 1, 4, 7], ["j", "r", "y", "p2", 2, 5, 8], ["l", "s", "y", "p2", 3, 6, 9]]);
            pt.PivotCache.Refresh();
        }, [1, 4, 11, 12, 13, 15]),
        ("refresh without the first data field", pt =>
        {
            SetData(pt, ["a", "d", "e", "p", "x", "V2", "Free"], [["k", "r", "x", "p1", 1, 4, 7], ["j", "r", "y", "p2", 2, 5, 8], ["l", "s", "y", "p2", 3, 6, 9]]);
            pt.PivotCache.Refresh();
        }, [2, 6, 16, 17]),
        ("different cache", pt =>
        {
            var ws = pt.Worksheet.Workbook.AddWorksheet("Other");
            ws.Cell("A1").InsertData(new object[] { new object[] { "V2", "V1", "p", "e", "d", "a" }, new object[] { 1, 2, "p2", "y", "s", "j" }, new object[] { 3, 4, "p1", "x", "r", "l" }, new object[] { 3, 4, "p1", "x", "r", "k" } });
            pt.PivotCache = pt.Worksheet.Workbook.PivotCaches.Add(ws.Range("A1:F4"));
        }, []),
    }.Select(data => new TestCaseData(data.Change, data.Removed).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("323")]
    public void Format_follows_its_objects(Action<IXLPivotTable> change, int[] removed)
    {
        using var file = CreateFile();
        var expected = ReadAreas(file).Where(area => !removed.Contains(area.Number)).Select(area => area.Text).ToList();
        Assert.AreEqual(Areas.Length * 2, ReadAreas(file).Count);
        using var wb = new XLWorkbook(file);

        change(wb.Worksheet("P").PivotTables.Single());

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            AssertAreas(expected, saved);
            using var loaded = new XLWorkbook(saved);
            using var savedAfterLoad = PackageEditor.Save(loaded);
            AssertAreas(expected, savedAfterLoad);
        }
    }

    [Test]
    [Issue("323")]
    public void Format_follows_its_objects_after_a_failed_save([Values] bool isFailedInPlace)
    {
        using var file = CreateFile();
        var expected = ReadAreas(file).Where(area => area.Number is not (2 or 6 or 16 or 17)).Select(area => area.Text).ToList();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("P").PivotTables.Single().Values.Remove("V1");
        var failing = wb.AddWorksheet("Failing");
        failing.Cell("A1").InsertData(new[] { "h", "1" });
        failing.Range("A1:A2").CreateTable();
        failing.Row(2).Delete();
        Assert.Throws<EmptyTableException>(() =>
        {
            if (isFailedInPlace)
                wb.Save();
            else
                PackageEditor.Save(wb).Dispose();
        });
        failing.Delete();

        for (var i = 0; i < 2; i++)
        {
            wb.Save(validate: true);
            AssertAreas(expected, file);
        }
    }

    /// <summary>
    /// A copy of a pivot table has no formats. A change of the copy must not change the formats of the original.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Copy_of_a_sheet_has_no_wrong_index([Values] bool isSameWorkbook)
    {
        using var file = CreateFile();
        var expected = ReadAreas(file).Select(area => area.Text).ToList();
        using var wb = new XLWorkbook(file);
        using var other = new XLWorkbook();

        var copy = wb.Worksheet("P").CopyTo(isSameWorkbook ? wb : other, "Copy").PivotTables.Single();
        copy.Values.Remove("V1");
        copy.RowLabels.Clear();

        using var saved = PackageEditor.Save(wb);
        AssertAreas(expected, saved);
        using var savedCopy = PackageEditor.Save(isSameWorkbook ? wb : other);
        var copyPath = GetPaths(savedCopy, "xl/pivotTables/pivotTable").Last();
        Assert.IsEmpty(PackageEditor.Read(savedCopy, copyPath).Descendants(Main + "pivotArea"));
    }

    /// <summary>
    /// The sheet has the rule of a conditional format, and the pivot table has the areas. A rule without areas must go.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Conditional_format_without_an_area_is_not_in_the_sheet()
    {
        using var file = CreateFile(table =>
        {
            foreach (var area in table.Descendants(Main + "pivotAreas").Single().Elements().Skip(1).ToList())
                area.Remove();
        });
        using var wb = new XLWorkbook(file);
        wb.Worksheet("P").PivotTables.Single().Values.Remove("V2");

        using var saved = PackageEditor.Save(wb);

        Assert.IsNull(PackageEditor.Read(saved, TablePath).Element(Main + "conditionalFormats"));
        Assert.IsEmpty(PackageEditor.Read(saved, "xl/worksheets/sheet2.xml").Elements(Main + "conditionalFormatting"));
    }

    /// <summary>
    /// The compact form has one header for all fields of an axis. Its position is always the first one.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Common_header_of_the_compact_form_stays_at_the_first_position([Values] bool isRefresh)
    {
        using var wb = CreateWorkbook();
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        pivotTable.Layout = XLPivotLayout.Compact;
        pivotTable.RowLabels.Get("d").StyleFormats.Header.Style.Font.Bold = true;

        if (isRefresh)
        {
            wb.Worksheet("Data").Cell("A1").Value = "x";
            pivotTable.PivotCache.Refresh();
        }
        else
        {
            pivotTable.RowLabels.Remove("a");
        }

        using var saved = PackageEditor.Save(wb);
        var area = PackageEditor.Read(saved, TablePath).Descendants(Main + "pivotArea").Single();
        Assert.AreEqual("1 0", $"{area.Attribute("field")!.Value} {area.Attribute("fieldPosition")!.Value}");
    }

    /// <summary>
    /// The user can keep an object of the API. The change of its style must use the current indexes, also for a format that already
    /// exists.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Kept_object_uses_the_current_indexes([Values] bool isFormatOld, [Values] bool isRefresh)
    {
        using var wb = CreateWorkbook();
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        pivotTable.Layout = XLPivotLayout.Tabular;

        // A refresh sets the automatic subtotal.
        var rowField = pivotTable.RowLabels.Get("d").AddSubtotal(XLSubtotalFunction.Automatic);
        var value = pivotTable.Values.Get("V2");
        IXLPivotStyleFormat[] formats =
        [
            rowField.StyleFormats.Header,
            rowField.StyleFormats.Label,
            rowField.StyleFormats.Subtotal,
            rowField.StyleFormats.DataValuesFormat.AndWith(rowField, item => item.GetText() == "s").ForValueField(value),
            rowField.StyleFormats.DataValuesFormat.AndWith(pivotTable.ColumnLabels.Get("e")),
        ];
        if (isFormatOld)
            SetFonts(font => font.Italic = true);

        if (isRefresh)
        {
            SetData(pivotTable, ["Free", "V2", "V1", "p", "e", "d", "a"], [[9, 6, 3, "p2", "y", "s", "l"], [8, 5, 2, "p2", "y", "r", "k"], [7, 4, 1, "p1", "x", "r", "j"]]);
            pivotTable.PivotCache.Refresh();
        }
        else
        {
            pivotTable.RowLabels.Remove("a");
            pivotTable.Values.Remove("V1");
        }

        SetFonts(font => font.Bold = true);
        value.NumberFormat.Format = "0.0";

        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[]
        {
            "field d at axisRow d",
            "d:",
            "d:",
            "d: d:s data:V2",
            "d: e:",
        }, ReadAreas(saved).Select(area => area.Text));
        Assert.AreEqual(1, PackageEditor.Read(saved, "xl/styles.xml").Element(Main + "dxfs")!.Elements().Count());
        Assert.AreEqual("0.0", pivotTable.Values.Get("V2").NumberFormat.Format);

        void SetFonts(Action<IXLFont> change)
        {
            foreach (var format in formats)
                change(format.Style.Font);
        }
    }

    [Test]
    [Issue("323")]
    public void Kept_value_field_that_is_gone_keeps_its_name([Values] bool isRemovedFirst)
    {
        using var wb = CreateWorkbook();
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        var value = pivotTable.Values.Get("V1");
        var customName = value.CustomName;
        if (isRemovedFirst)
            pivotTable.Values.Remove("V1");

        SetData(pivotTable, ["Free", "x", "V2", "p", "e", "d", "a"], [[9, 6, 3, "p2", "y", "s", "l"]]);
        pivotTable.PivotCache.Refresh();

        Assert.AreEqual(("V1", customName), (value.SourceName, value.CustomName));
        Assert.IsFalse(pivotTable.Values.Contains(value));
    }

    [Test]
    [Issue("323")]
    public void Kept_object_does_not_add_a_format_for_an_object_that_is_gone()
    {
        using var wb = CreateWorkbook();
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        var rowField = pivotTable.RowLabels.Get("a");
        var values = pivotTable.ColumnLabels.Get(XLConstants.PivotTable.ValuesSentinalLabel);
        var value = pivotTable.Values.Get("V1");
        var item = rowField.StyleFormats.DataValuesFormat.AndWith(rowField, value => value.GetText() == "j");
        var dataField = pivotTable.RowLabels.Get("d").StyleFormats.DataValuesFormat.ForValueField(value);
        IXLPivotStyleFormat[] formats = [rowField.StyleFormats.Header, rowField.StyleFormats.Label, rowField.StyleFormats.Subtotal, rowField.StyleFormats.DataValuesFormat];

        // The item is gone.
        wb.Worksheet("Data").Cell("A3").Value = "new";
        pivotTable.PivotCache.Refresh();
        Assert.Throws<InvalidOperationException>(() => _ = item.Style.Font.Bold);

        // The data field is gone, and thus the 'data' field too.
        pivotTable.Values.Remove("V1");
        Assert.Throws<InvalidOperationException>(() => _ = dataField.Style.Font.Bold);
        Assert.Throws<InvalidOperationException>(() => _ = values.StyleFormats.Label.Style.Font.Bold);

        // The field is not on an axis.
        pivotTable.RowLabels.Remove("a");
        foreach (var format in formats)
            Assert.Throws<InvalidOperationException>(() => _ = format.Style.Font.Bold);

        // The field is a filter now, so it has no header on the rows.
        pivotTable.ReportFilters.Add("a");
        Assert.Throws<InvalidOperationException>(() => _ = formats[0].Style.Font.Bold);

        // The field is gone.
        wb.Worksheet("Data").Cell("A1").Value = "x";
        pivotTable.PivotCache.Refresh();
        Assert.AreEqual("a", rowField.SourceName);
        Assert.Throws<InvalidOperationException>(() => _ = rowField.Offset);
        foreach (var format in formats)
            Assert.Throws<InvalidOperationException>(() => _ = format.Style.Font.Bold);

        using var saved = PackageEditor.Save(wb);
        Assert.IsEmpty(ReadAreas(saved));
    }

    [Test]
    [Issue("323")]
    public void Kept_filter_selects_the_item_of_its_field_after_a_refresh()
    {
        using var wb = CreateWorkbook();
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        var filter = pivotTable.ReportFilters.Get("p");
        filter.AddSelectedValue("p1");
        SetData(pivotTable, ["Free", "p", "a", "d", "e", "V1", "V2"], [[7, "p2", "k", "r", "x", 1, 4], [8, "p1", "j", "r", "y", 2, 5], [9, "p3", "l", "s", "y", 3, 6]]);

        pivotTable.PivotCache.Refresh();
        filter.AddSelectedValue("p3");

        Assert.AreEqual(1, filter.Offset);
        CollectionAssert.AreEqual(new XLCellValue[] { "p3" }, pivotTable.ReportFilters.Get("p").SelectedValues);
        CollectionAssert.AreEqual(new XLCellValue[] { "p3" }, filter.SelectedValues);
        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        CollectionAssert.AreEqual(new XLCellValue[] { "p3" }, loaded.Worksheet("P").PivotTables.Single().ReportFilters.Get("p").SelectedValues);

        pivotTable.ReportFilters.Remove("p");
        Assert.IsEmpty(filter.SelectedValues);
        Assert.Throws<InvalidOperationException>(() => filter.AddSelectedValue("p1"));
    }

    /// <summary>
    /// A file can have the item of a subtotal before the other items. ClosedXML moves it to the end, so the other items get a
    /// different index.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Index_of_an_item_follows_the_item_after_a_change_of_the_subtotals()
    {
        using var file = CreateFile(table =>
        {
            foreach (var items in table.Descendants(Main + "items"))
            {
                var subtotal = items.Elements().SingleOrDefault(item => item.Attribute("t") is not null);
                subtotal?.Remove();
                items.AddFirst(subtotal ?? new XElement(Main + "item", new XAttribute("t", "default")));
                items.SetAttributeValue("count", items.Elements().Count());
                items.Parent!.Attribute("defaultSubtotal")?.Remove();
            }

            // The index of the item 'p2' and of the item 'j' after the move of the subtotal.
            table.Descendants(Main + "pageField").Single().SetAttributeValue("item", 2);
            var dataField = table.Descendants(Main + "dataField").First();
            dataField.SetAttributeValue("showDataAs", "difference");
            dataField.SetAttributeValue("baseField", 0);
            dataField.SetAttributeValue("baseItem", 2);
            foreach (var x in table.Descendants(Main + "pivotArea").Where(area => area.Attribute("cacheIndex") is null).Descendants(Main + "reference").Where(reference => reference.Attribute("field")!.Value != "4294967294" && reference.Attribute("byPosition") is null).Elements())
                x.SetAttributeValue("v", (int)x.Attribute("v")! + 1);
        });
        var expected = ReadAreas(file).Where(area => area.Number is not (1 or 4 or 11 or 12 or 13 or 15)).Select(area => area.Text).ToList();
        using var wb = new XLWorkbook(file);
        var pivotTable = (XLPivotTable)wb.Worksheet("P").PivotTables.Single();
        var value = pivotTable.Values.Get("V1");
        Assert.AreEqual((XLCellValue)"j", value.BaseItemValue);

        pivotTable.PivotFields[2].RemoveSubtotal(XLSubtotalFunction.Automatic);
        pivotTable.PivotFields[3].SynchronizeItems(2);
        pivotTable.RowLabels.Remove("a");

        Assert.AreEqual((XLCellValue)"j", value.BaseItemValue);
        CollectionAssert.AreEqual(new XLCellValue[] { "p2" }, pivotTable.ReportFilters.Single().SelectedValues);
        using var saved = PackageEditor.Save(wb);
        AssertAreas(expected, saved);
    }

    /// <summary>
    /// The change of the cache removes the subtotals of the old fields first. A format must not use the items after this step.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Format_follows_its_item_if_the_subtotal_is_before_the_items([Values] bool isRefresh)
    {
        using var file = CreateFile(table =>
        {
            KeepAreas(table, 1);
            var items = table.Descendants(Main + "items").First();
            items.Elements().SingleOrDefault(item => item.Attribute("t") is not null)?.Remove();
            items.AddFirst(new XElement(Main + "item", new XAttribute("t", "default")));
            items.SetAttributeValue("count", items.Elements().Count());
            items.Parent!.Attribute("defaultSubtotal")?.Remove();
            foreach (var x in table.Descendants(Main + "pivotArea").Select(area => area.Descendants(Main + "x").First()))
                x.SetAttributeValue("v", 2);
        });
        var expected = ReadAreas(file).Select(area => area.Text).ToList();
        Assert.AreEqual("1. a:j data:V2", expected[0]);
        using var wb = new XLWorkbook(file);
        var pivotTable = wb.Worksheet("P").PivotTables.Single();

        if (isRefresh)
            pivotTable.PivotCache.Refresh();
        else
            pivotTable.PivotCache = wb.PivotCaches.Add(wb.Worksheet("Data").Range("A1:F4"));

        using var saved = PackageEditor.Save(wb);
        AssertAreas(expected, saved);
    }

    /// <summary>
    /// The shared items of a file can have a value two times. The values after it must keep their indexes.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Format_follows_its_item_if_the_new_cache_has_a_value_two_times([Values(1, 2, 3)] int value)
    {
        using var original = new XLWorkbook();
        var ws = original.AddWorksheet("P");
        var data = original.AddWorksheet("Data");
        data.Cell("A1").InsertData(new object[] { "a", 3, 1, 2 });
        data.Cell("C1").InsertData(new object[] { "a", 1, 1, 2, 3 });
        var first = ws.PivotTables.Add("PT", ws.Cell("A1"), data.Range("A1:A4"));
        ws.PivotTables.Add("Other", ws.Cell("E1"), data.Range("C1:C5")).RowLabels.Add("a");
        first.RowLabels.Add("a").StyleFormats.DataValuesFormat.AndWith(first.RowLabels.Get("a"), item => item.GetNumber() == value).Style.Font.Bold = true;
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "pivotCache/pivotCacheDefinition2.xml", text =>
        {
            var cache = XElement.Parse(text);
            var items = cache.Descendants(Main + "sharedItems").Single();
            items.AddFirst(new XElement(items.Elements().First()));
            items.SetAttributeValue("count", 4);
            return cache.ToString();
        });
        using var wb = new XLWorkbook(file);
        var pivotTables = wb.Worksheet("P").PivotTables;

        pivotTables.PivotTable("PT").PivotCache = pivotTables.PivotTable("Other").PivotCache;

        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { $"a: a:{value}" }, ReadAreas(saved).Select(area => area.Text));
    }

    /// <summary>
    /// The records and the items of a pivot field have the indexes of the shared items. The load must keep a text that occurs two times,
    /// because the items after it have a larger index.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Load_keeps_a_text_that_the_shared_items_have_two_times([Values("k", "K")] string text)
    {
        using var original = CreateWorkbook();
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "pivotCache/pivotCacheDefinition1.xml", content =>
        {
            var cache = XElement.Parse(content);
            var items = cache.Descendants(Main + "sharedItems").First();
            items.Elements().First().AddAfterSelf(new XElement(Main + "s", new XAttribute("v", text)));
            items.SetAttributeValue("count", 4);
            return cache.ToString();
        });
        using var edited = PackageEditor.Edit(file, TablePath, content =>
        {
            var table = XElement.Parse(content);
            var items = table.Descendants(Main + "items").First();
            items.Elements().ElementAt(1).AddBeforeSelf(new XElement(Main + "item", new XAttribute("x", 3)));
            items.SetAttributeValue("count", items.Elements().Count());
            return table.ToString();
        });
        using var wb = new XLWorkbook(edited);
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        var rowField = pivotTable.RowLabels.Get("a");

        rowField.StyleFormats.DataValuesFormat.AndWith(rowField, item => item.GetText() == "l").Style.Font.Bold = true;

        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { "k", text, "j", "l" }, PackageEditor.Read(saved, "pivotCache/pivotCacheDefinition1.xml").Descendants(Main + "sharedItems").First().Elements().Select(item => item.Attribute("v")!.Value));
        CollectionAssert.AreEqual(new[] { "a: a:l" }, ReadAreas(saved).Select(area => area.Text));
    }

    /// <summary>
    /// Two items of a file can have the same value. A refresh makes one item of them.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Format_of_two_items_with_the_same_value_has_one_item_after_a_refresh()
    {
        using var original = CreateWorkbook();
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "pivotCache/pivotCacheDefinition1.xml", text =>
        {
            var cache = XElement.Parse(text);
            cache.Descendants(Main + "sharedItems").First().Elements().ElementAt(1).SetAttributeValue("v", "K");
            return cache.ToString();
        });
        using var wb = new XLWorkbook(file);
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        var rowField = pivotTable.RowLabels.Get("a");
        var format = rowField.StyleFormats.DataValuesFormat.AndWith(rowField, item => item.GetText().ToLowerInvariant() == "k");
        format.Style.Font.Bold = true;

        pivotTable.PivotCache.Refresh();

        Assert.IsTrue(format.Style.Font.Bold);
        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { "a: a:k" }, ReadAreas(saved).Select(area => area.Text));
    }

    /// <summary>
    /// The items of a format have the order of the items of the field. A refresh can change this order.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Kept_object_finds_its_format_after_a_new_order_of_its_items()
    {
        using var wb = CreateWorkbook();
        var pivotTable = wb.Worksheet("P").PivotTables.Single();
        var rowField = pivotTable.RowLabels.Get("a");
        var format = rowField.StyleFormats.DataValuesFormat.AndWith(rowField, item => item.GetText() != "l");
        format.Style.Font.Bold = true;
        SetData(pivotTable, ["a"], [["j"], ["k"], ["l"]]);

        pivotTable.PivotCache.Refresh();

        Assert.IsTrue(format.Style.Font.Bold);
        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { "a: a:j,k" }, ReadAreas(saved).Select(area => area.Text));
    }

    /// <summary>
    /// The items of an axis have the indexes of the items of each field. Excel makes them again, so a change removes them.
    /// </summary>
    [Test]
    [Issue("323")]
    public void Items_of_an_axis_go_if_an_item_of_a_field_gets_a_different_index()
    {
        foreach (var (name, change, areColumnItemsKept) in new (string, Action<XLPivotTable>, bool)[]
        {
            ("no change", _ => { }, true),
            ("removed subtotal of a field on the rows", pt => pt.PivotFields[0].RemoveSubtotal(XLSubtotalFunction.Automatic), true),
            ("removed subtotal", pt => pt.PivotFields[2].RemoveSubtotal(XLSubtotalFunction.Automatic), false),
            ("removed data field", pt => ((IXLPivotTable)pt).Values.Remove("V1"), false),
            ("refresh", pt => pt.PivotCache.Refresh(), false),
        })
        {
            using var file = CreateFile(table =>
            {
                var items = table.Descendants(Main + "pivotField").ElementAt(2).Element(Main + "items")!;
                if (items.Elements().All(item => item.Attribute("t") is null))
                {
                    items.Add(new XElement(Main + "item", new XAttribute("t", "default")));
                    items.SetAttributeValue("count", items.Elements().Count());
                    items.Parent!.Attribute("defaultSubtotal")?.Remove();
                }

                table.Element(Main + "rowItems")?.Remove();
                table.Element(Main + "colItems")?.Remove();
                table.Element(Main + "rowFields")!.AddAfterSelf(CreateItems("rowItems", [1, 0]));
                table.Element(Main + "colFields")!.AddAfterSelf(CreateItems("colItems", [1, 0], [1, 1]));
            });
            using var wb = new XLWorkbook(file);

            change((XLPivotTable)wb.Worksheet("P").PivotTables.Single());

            using var saved = PackageEditor.Save(wb);
            var columnItems = PackageEditor.Read(saved, TablePath).Element(Main + "colItems")?.Elements().ToList() ?? [];
            Assert.AreEqual(areColumnItemsKept ? 2 : 0, columnItems.Count(item => item.HasElements), name);
        }

        static XElement CreateItems(string name, params int[][] items)
        {
            return new XElement(Main + name,
                new XAttribute("count", items.Length),
                items.Select(item => new XElement(Main + "i", item.Select(index => new XElement(Main + "x", new XAttribute("v", index))))));
        }
    }

    [Test]
    [Issue("323")]
    public void New_base_field_removes_the_base_item_of_the_old_field()
    {
        using var wb = CreateWorkbook();
        var value = wb.Worksheet("P").PivotTables.Single().Values.Get("V1");
        value.ShowAsDifferenceFrom("a").And("l");

        value.ShowAsRunningTotalIn("d");

        Assert.AreEqual((XLCellValue)Blank.Value, value.BaseItemValue);
        using (var saved = PackageEditor.Save(wb))
            Assert.IsNull(PackageEditor.Read(saved, TablePath).Descendants(Main + "dataField").First().Attribute("baseItem"));

        // The next and the previous item are not an index.
        value.ShowAsDifferenceFrom("a").AndNext();
        value.SetBaseFieldName("d");
        Assert.AreEqual(XLPivotCalculationItem.Next, value.CalculationItem);
    }

    private static void SetData(IXLPivotTable pivotTable, string[] names, XLCellValue[][] rows)
    {
        var ws = pivotTable.Worksheet.Workbook.Worksheet("Data");
        for (var column = 0; column < names.Length; column++)
        {
            ws.Cell(1, column + 1).Value = names[column];
            for (var row = 0; row < rows.Length; row++)
                ws.Cell(row + 2, column + 1).Value = rows[row][column];
        }
    }

    /// <summary>
    /// Create a workbook with a pivot table. <c>a</c> and <c>d</c> are on the rows, <c>e</c> and the values are on the columns,
    /// <c>p</c> is a filter, and <c>V1</c> and <c>V2</c> are the data fields.
    /// </summary>
    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        var ws = wb.AddWorksheet("P");
        data.Cell("A1").InsertData(new object[]
        {
            new object[] { "a", "d", "e", "p", "V1", "V2", "Free" },
            new object[] { "k", "r", "x", "p1", 1, 4, 7 },
            new object[] { "j", "r", "y", "p2", 2, 5, 8 },
            new object[] { "l", "s", "y", "p2", 3, 6, 9 },
        });
        var pivotTable = ws.PivotTables.Add("PT", ws.Cell("B4"), data.Range("A1:G4"));
        pivotTable.RowLabels.Add("a");
        pivotTable.RowLabels.Add("d");
        pivotTable.ColumnLabels.Add("e");
        pivotTable.ReportFilters.Add("p");
        pivotTable.Values.Add("V1");
        pivotTable.Values.Add("V2");
        return wb;
    }

    /// <summary>
    /// Create a file with a format and an area of a conditional format for each area. The offset is the number of the area.
    /// </summary>
    private static MemoryStream CreateFile(Action<XElement> change = null)
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet("P");
        var format = new XLConditionalFormat(ws, new XLAreaList(Area.Parse("C6:E9")));
        format.WhenGreaterThan(1).Fill.SetBackgroundColor(XLColor.Yellow);
        ((XLPivotTable)ws.PivotTables.Single<IXLPivotTable>()).AddConditionalFormat(new XLPivotConditionalFormat(format));
        return PackageEditor.Edit(PackageEditor.Save(wb), TablePath, text =>
        {
            var table = XElement.Parse(text);

            // The items of a field can have a different order than the shared items.
            var items = table.Descendants(Main + "pivotField").First().Descendants(Main + "item").ToList();
            items[0].SetAttributeValue("x", 2);
            items[2].SetAttributeValue("x", 0);
            foreach (var pivotAreas in new[] { new XElement(Main + "formats"), table.Descendants(Main + "pivotAreas").Single() })
            {
                for (var i = 0; i < Areas.Length; i++)
                {
                    var area = XElement.Parse(ReplaceNames(Areas[i]).Replace("<pivotArea", $"<pivotArea xmlns='{Main}'").Replace("'-2'><x", "'4294967294'><x").Replace("reference field='-2'", "reference field='4294967294'"));
                    area.SetAttributeValue("offset", "A" + (i + 1));
                    foreach (var list in area.DescendantsAndSelf().Where(element => element.Name.LocalName is "references" or "reference"))
                        list.SetAttributeValue("count", list.Elements().Count());

                    pivotAreas.Add(pivotAreas.Name.LocalName == "formats" ? new XElement(Main + "format", new XAttribute("action", "blank"), area) : area);
                }

                pivotAreas.SetAttributeValue("count", Areas.Length);
                if (pivotAreas.Parent is null)
                    table.Element(Main + "conditionalFormats")!.AddBeforeSelf(pivotAreas);
            }

            change?.Invoke(table);
            return table.ToString();
        });

        static string ReplaceNames(string area)
        {
            string[] names = ["{a}", "{d}", "{e}", "{p}"];
            for (var i = 0; i < names.Length; i++)
                area = area.Replace(names[i], i.ToString());

            foreach (var (name, index) in new[] { ("{V1}", 0), ("{V2}", 1), ("{shared a:j}", 1), ("{a:l}", 0), ("{a:j}", 1), ("{a:k}", 2), ("{e:y}", 1), ("{p:p2}", 1) })
                area = area.Replace(name, index.ToString());

            return area;
        }
    }

    /// <summary>
    /// Remove the formats and the areas with a different number.
    /// </summary>
    private static void KeepAreas(XElement table, params int[] numbers)
    {
        foreach (var list in new[] { table.Element(Main + "formats")!, table.Descendants(Main + "pivotAreas").Single() })
        {
            foreach (var item in list.Elements().Where(item => !numbers.Contains(int.Parse(item.DescendantsAndSelf(Main + "pivotArea").Single().Attribute("offset")!.Value[1..]))).ToList())
                item.Remove();

            list.SetAttributeValue("count", numbers.Length);
        }
    }

    private static void AssertAreas(List<string> expected, MemoryStream stream)
    {
        // The order of the data and the case of a text can be different after a refresh.
        CollectionAssert.AreEqual(expected, ReadAreas(stream).Select(area => area.Text.ToLowerInvariant().Replace("v1", "V1").Replace("v2", "V2").Replace("axisrow", "axisRow").Replace("axiscol", "axisCol").Replace("axispage", "axisPage").Replace("axisvalues", "axisValues")));
        var table = PackageEditor.Read(stream, TablePath);
        foreach (var list in table.Descendants().Where(element => element.Name.LocalName is "formats" or "pivotAreas" or "conditionalFormats"))
            Assert.AreEqual(list.Elements().Count(), (int)list.Attribute("count")!);
    }

    /// <summary>
    /// Read the areas with the names of the objects in place of the indexes. A wrong index throws an exception.
    /// </summary>
    private static List<(int Number, string Text)> ReadAreas(MemoryStream stream)
    {
        var table = PackageEditor.Read(stream, TablePath);
        var cachePath = PackageEditor.Read(stream, TablePath.Replace("pivotTables/", "pivotTables/_rels/") + ".rels").Elements().Single().Attribute("Target")!.Value;
        var cache = PackageEditor.Read(stream, cachePath.Replace("../", "xl/").TrimStart('/'));
        var cacheFields = cache.Element(Main + "cacheFields")!.Elements().ToList();
        return table.Descendants(Main + "pivotArea").Select(area =>
        {
            var parts = new List<string>();
            var number = area.Attribute("offset") is { } offset ? int.Parse(offset.Value[1..]) : 0;
            if (number != 0)
                parts.Add(number + ".");

            if (area.Attribute("field") is { } field)
                parts.Add("field " + GetFieldName((int)field));

            if (area.Attribute("axis")?.Value is { } axis)
            {
                var position = (int)area.Attribute("fieldPosition")!;
                parts.Add($"at {axis} " + axis switch
                {
                    "axisRow" => GetFieldName((int)table.Element(Main + "rowFields")!.Elements().ElementAt(position).Attribute("x")!),
                    "axisCol" => GetFieldName((int)table.Element(Main + "colFields")!.Elements().ElementAt(position).Attribute("x")!),
                    "axisPage" => GetFieldName((int)table.Element(Main + "pageFields")!.Elements().ElementAt(position).Attribute("fld")!),
                    _ => GetDataFieldName(position)
                });
            }

            foreach (var reference in area.Descendants(Main + "reference"))
            {
                var index = unchecked((int)(uint)reference.Attribute("field")!);
                var items = reference.Elements().Select(item => (int)item.Attribute("v")!).Select(item =>
                    index == -2 ? GetDataFieldName(item)
                    : reference.Attribute("byPosition") is not null ? "position " + item
                    : area.Attribute("cacheIndex") is not null ? GetSharedItem(index, item)
                    : GetSharedItem(index, (int)table.Descendants(Main + "pivotField").ElementAt(index).Descendants(Main + "item").ElementAt(item).Attribute("x")!));
                parts.Add($"{GetFieldName(index)}:{string.Join(",", items.Order(StringComparer.OrdinalIgnoreCase))}");
            }

            return (number, string.Join(" ", parts));
        }).ToList();

        string GetFieldName(int index) => index == -2 ? "data" : cacheFields[index].Attribute("name")!.Value;

        string GetSharedItem(int field, int index) => cacheFields[field].Element(Main + "sharedItems")!.Elements().ElementAt(index).Attribute("v")!.Value;

        string GetDataFieldName(int index) => table.Element(Main + "dataFields")!.Elements().ElementAt(index).Attribute("name")!.Value;
    }

    private static List<string> GetPaths(MemoryStream stream, string path)
    {
        using var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Select(entry => entry.FullName).Where(name => name.StartsWith(path)).OrderBy(name => name.Length).ThenBy(name => name).ToList();
    }
}
