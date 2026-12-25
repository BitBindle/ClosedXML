using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace ClosedXML.Tests.Excel.PivotTables;

/// <summary>
/// The definition of a pivot table can have elements that ClosedXML has no model for. A save must keep them. They refer to fields,
/// items and data fields by index, and Excel repairs a file with a wrong index. So a save must not write an element that no longer
/// applies.
/// </summary>
[TestFixture]
public class PivotTableOtherContentTests
{
    private const string TablePath = "xl/pivotTables/pivotTable.xml";
    private const string SheetPath = "xl/worksheets/sheet2.xml";
    private const string RuleId = "{0D9A7A3B-6F0E-4B8E-9D3C-2B1A4C5D6E7F}";
    private const string UnknownUri = "{11111111-2222-3333-4444-555555555555}";
    private const string DefaultsUri = "{747A6164-185A-40DC-8AA5-F01512510D54}";
    private const string CellDataUri = "{44433962-1CF7-4059-B4EE-95C3D5FFCF73}";
    private static readonly XNamespace Main = PackageEditor.Main;
    private static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    private static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    /// <summary>
    /// The content of the file from the method CreateFile. A reference has the text <c>field:value</c>.
    /// </summary>
    private static readonly string[] Content =
    [
        "sort of Row by -2:1",
        "sort of Col by -2:0 0:1",
        "rank of Row by 1",
        "measure filter of Col",
        "chart format 0: -2:0 1:0",
        "chart format 1: -2:1",
        "chart format 2: at axisCol 1",
        "chart format 3:",
        "pivotHierarchies",
        "filter 1 of Row",
        "filter 2 of Col by 1",
        "filter 3 of Page",
        "rowHierarchiesUsage",
        "colHierarchiesUsage",
        "V2 as rankDescending",
        "ext " + DefaultsUri,
        "ext " + UnknownUri,
    ];

    private static readonly TestCaseData[] Changes = new (string Name, Action<IXLPivotTable> Change, string[] Removed, string[] Added)[]
    {
        ("other properties of the pivot table", pt => pt.SetShowGrandTotalsRows(false).SetErrorValueReplacement("e"), [], []),
        ("move of the row field to the columns", pt =>
        {
            pt.RowLabels.Remove("Row");
            pt.ColumnLabels.Add("Row");
        }, ["sort of Col by -2:0 0:1", "filter 1 of Row", "rowHierarchiesUsage", "colHierarchiesUsage"], []),
        ("move of the column field to the filters", pt =>
        {
            pt.ColumnLabels.Remove("Col");
            pt.ReportFilters.Add("Col");
        }, ["sort of Col by -2:0 0:1", "measure filter of Col", "chart format 0: -2:0 1:0", "chart format 2: at axisCol 1", "filter 2 of Col by 1", "colHierarchiesUsage"], ["chart format 2: at axisCol 0"]),
        ("move of the row field to the filters", pt =>
        {
            pt.RowLabels.Remove("Row");
            pt.ReportFilters.Add("Row");
        }, ["sort of Row by -2:1", "sort of Col by -2:0 0:1", "filter 1 of Row", "rowHierarchiesUsage"], []),
        ("remove of the row field and new add", pt =>
        {
            pt.RowLabels.Remove("Row");
            pt.RowLabels.Add("Row");
        }, ["sort of Col by -2:0 0:1", "filter 1 of Row"], []),
        ("new row field", pt => pt.RowLabels.Add("Free"), ["rowHierarchiesUsage"], []),
        ("remove of the first data field", pt => pt.Values.Remove("V1"),
            ["sort of Row by -2:1", "sort of Col by -2:0 0:1", "rank of Row by 1", "chart format 0: -2:0 1:0", "chart format 1: -2:1", "chart format 2: at axisCol 1", "filter 2 of Col by 1", "colHierarchiesUsage"],
            ["sort of Row by -2:0", "rank of Row by 0", "chart format 1: -2:0", "filter 2 of Col by 0"]),
        ("remove of the last data field", pt => pt.Values.Remove("V2"),
            ["sort of Row by -2:1", "rank of Row by 1", "measure filter of Col", "chart format 1: -2:1", "chart format 2: at axisCol 1", "filter 2 of Col by 1", "colHierarchiesUsage", "V2 as rankDescending"], []),
        ("new data field", pt => pt.Values.Add("Free"), [], []),
        ("remove of all data fields", pt => pt.Values.Clear(),
            ["sort of Row by -2:1", "sort of Col by -2:0 0:1", "rank of Row by 1", "measure filter of Col", "chart format 0: -2:0 1:0", "chart format 1: -2:1", "chart format 2: at axisCol 1", "filter 2 of Col by 1", "colHierarchiesUsage", "V2 as rankDescending"], []),
        ("new sort type", pt => pt.RowLabels.Single().SetSort(XLPivotSortType.Ascending), ["sort of Row by -2:1"], []),
        ("same sort type", pt => pt.RowLabels.Single().SetSort(XLPivotSortType.Descending), ["sort of Row by -2:1"], []),
        ("new selected value", pt => pt.ReportFilters.Single().AddSelectedValue("p2"), [], []),
        ("new selected value in a pivot table with one filter for a field", pt =>
        {
            pt.AllowMultipleFilters = false;
            pt.ReportFilters.Single().AddSelectedValue("p2");
        }, ["filter 3 of Page"], []),
        ("new calculation", pt => pt.Values.Get("V2").ShowAsPercentageOfRow(), ["V2 as rankDescending"], []),
        ("no base field", pt => pt.Values.Get("V2").SetBaseFieldName(null), ["V2 as rankDescending"], []),
        ("new subtotal", pt => pt.ColumnLabels.Get("Col").AddSubtotal(XLSubtotalFunction.Sum), [], []),
        ("refresh of the cache", pt => pt.PivotCache.Refresh(),
            ["sort of Row by -2:1", "sort of Col by -2:0 0:1", "rank of Row by 1", "measure filter of Col", "chart format 0: -2:0 1:0", "pivotHierarchies", "filter 1 of Row", "filter 2 of Col by 1", "filter 3 of Page", "rowHierarchiesUsage", "colHierarchiesUsage", "V2 as rankDescending"], []),
        ("move of the pivot table", pt => pt.Worksheet.Row(1).InsertRowsAbove(3), [], []),
        ("new name", pt => pt.Name = "Renamed", [], []),
    }.Select(data => new TestCaseData(data.Change, data.Removed, data.Added).SetArgDisplayNames(data.Name)).ToArray();

    [Test]
    [Issue("321")]
    public void Save_without_a_change_keeps_the_content()
    {
        using var file = CreateFile();
        var expected = ReadTable(file);
        CollectionAssert.AreEqual(Content, ReadContent(file));
        using var wb = new XLWorkbook(file);

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            Assert.AreEqual(expected, ReadTable(saved));
            using var loaded = new XLWorkbook(saved);
            using var savedAfterLoad = PackageEditor.Save(loaded);
            Assert.AreEqual(expected, ReadTable(savedAfterLoad));
        }
    }

    [TestCaseSource(nameof(Changes))]
    [Issue("321")]
    public void Change_removes_only_the_content_that_no_longer_applies(Action<IXLPivotTable> change, string[] removed, string[] added)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var expected = Content.Except(removed).Concat(added).ToList();

        change(GetTable(wb));

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            CollectionAssert.AreEquivalent(expected, ReadContent(saved));
            using var loaded = new XLWorkbook(saved);
            using var savedAfterLoad = PackageEditor.Save(loaded);
            CollectionAssert.AreEquivalent(expected, ReadContent(savedAfterLoad));
        }
    }

    [Test]
    [Issue("321")]
    public void Save_after_a_failed_save_keeps_the_content([Values] bool isFailedInPlace)
    {
        using var file = CreateFile();
        var expected = ReadTable(file);
        using var wb = new XLWorkbook(file);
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
            Assert.AreEqual(expected, ReadTable(file));
        }
    }

    /// <summary>
    /// The copy has the items in the order of the cache. So the item of the field <c>Row</c> has a different index there. The copy
    /// has no chart, and the hierarchies are only in the same cache.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Copy_of_a_sheet_has_the_content_with_its_own_indexes([Values] bool isSameWorkbook, [Values] bool isChangedLater)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        using var other = new XLWorkbook();
        var target = isSameWorkbook ? wb : other;
        var copy = (XLPivotTable)((XLWorksheet)wb.Worksheet("P").CopyTo(target, "Copy")).PivotTables.Single<IXLPivotTable>();
        var expected = Content.Where(line => !line.StartsWith("chart format") && !line.StartsWith("rank") && (isSameWorkbook || !line.Contains("ierarchies")))
            .Select(line => line.Replace("0:1", "0:0"))
            .ToList();
        if (isChangedLater)
        {
            // The change of a copy doesn't change the original pivot table.
            copy.Values.Remove("V1");
            copy.RowLabels.Clear();
            copy.Values.Get("V2").ShowAsNormal();
            expected = new[] { "measure filter of Col", "filter 2 of Col by 0", "filter 3 of Page", "ext " + DefaultsUri, "ext " + UnknownUri }
                .Concat(isSameWorkbook ? ["pivotHierarchies"] : [])
                .ToList();
        }

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(target);
            var paths = GetPaths(saved, "pivotTables/pivotTable");
            Assert.AreEqual(isSameWorkbook ? 2 : 1, paths.Count);
            var copyPath = paths.Single(path => path != TablePath || !isSameWorkbook);
            CollectionAssert.AreEquivalent(expected, ReadContent(saved, copyPath));
            if (isSameWorkbook)
                CollectionAssert.AreEqual(Content, ReadContent(saved));
        }
    }

    /// <summary>
    /// The chart has the ids of the chart formats.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Pivot_chart_and_its_formats_stay()
    {
        using var file = CreateFile();
        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var sheetPart = document.WorkbookPart!.WorksheetParts.Single(part => part.PivotTableParts.Any());
            var drawingPart = sheetPart.AddNewPart<DrawingsPart>("rIdDrawing");
            var chartPart = drawingPart.AddNewPart<ChartPart>("rIdChart");
            chartPart.ChartSpace = new C.ChartSpace(
                new C.PivotSource(new C.PivotTableName("[file.xlsx]P!PT"), new C.FormatId { Val = 0 }),
                new C.Chart(new C.PivotFormats(new C.PivotFormat(new C.Index { Val = 1 })), new C.PlotArea(new C.PieChart(new C.PieChartSeries(new C.Index { Val = 0 }, new C.Order { Val = 0 })))));
            drawingPart.WorksheetDrawing = new DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing();
            sheetPart.Worksheet!.AddChild(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = "rIdDrawing" });
        }

        var chart = PackageEditor.Read(file, GetPaths(file, "charts/chart").Single()).ToString();
        using var wb = new XLWorkbook(file);
        GetTable(wb).ShowGrandTotalsRows = false;

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            Assert.AreEqual(chart, PackageEditor.Read(saved, GetPaths(saved, "charts/chart").Single()).ToString());
            CollectionAssert.AreEqual(Content, ReadContent(saved));
        }
    }

    [Test]
    [Issue("321")]
    public void Extension_does_not_depend_on_the_order_of_the_extensions()
    {
        using var file = EditTable(CreateFile(), table =>
        {
            var extensions = table.Element(Main + "extLst")!;
            var first = extensions.Elements().First();
            first.Remove();
            extensions.Add(first);
            var definition = first.Elements().Single();
            definition.SetAttributeValue("enableEdit", "1");
            definition.SetAttributeValue("hideValuesRow", "1");
        });
        using var wb = new XLWorkbook(file);

        var pivotTable = GetTable(wb);

        Assert.IsTrue(pivotTable.EnableCellEditing);
        Assert.IsFalse(pivotTable.ShowValuesRow);
        Assert.AreEqual("Title", pivotTable.Title);
    }

    [Test]
    [Issue("321")]
    public void Field_keeps_its_extension_after_a_change_of_the_repeated_labels()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var field = GetTable(wb).RowLabels.Single();
        Assert.IsTrue(field.RepeatItemLabels);

        field.RepeatItemLabels = false;
        using var savedWithout = PackageEditor.Save(wb);
        var extension = ReadField(savedWithout).Descendants(X14 + "pivotField").Single();
        Assert.IsNull(extension.Attribute("fillDownLabels"));
        Assert.AreEqual("0", extension.Attribute("ignore")!.Value);

        field.RepeatItemLabels = true;
        using var savedWith = PackageEditor.Save(wb);
        extension = ReadField(savedWith).Descendants(X14 + "pivotField").Single();
        Assert.AreEqual("1", extension.Attribute("fillDownLabels")!.Value);
        Assert.AreEqual("0", extension.Attribute("ignore")!.Value);

        static XElement ReadField(MemoryStream stream) => PackageEditor.Read(stream, TablePath).Descendants(Main + "pivotField").First();
    }

    [Test]
    [Issue("321")]
    public void Title_and_description_are_the_alternative_text()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var pivotTable = GetTable(wb);
        Assert.AreEqual("Title", pivotTable.Title);
        Assert.AreEqual("Description", pivotTable.Description);

        pivotTable.SetTitle("<New>\n").SetDescription(null);

        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual("<New>\n", GetTable(loaded).Title);
        Assert.IsNull(GetTable(loaded).Description);
        Assert.IsNull(PackageEditor.Read(saved, TablePath).Descendants(X14 + "pivotTableDefinition").Single().Attribute("altTextSummary"));
        Assert.Throws<ArgumentOutOfRangeException>(() => pivotTable.Title = new string('a', 2001));
        Assert.Throws<ArgumentOutOfRangeException>(() => pivotTable.Description = new string('a', 2001));
    }

    /// <summary>
    /// The rule in the extension list of the sheet and the item in the part of the pivot table must have the same id and the same
    /// priority. The save gives new priorities to the rules.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Conditional_format_of_the_extension_follows_its_rule([Values] bool hasRule)
    {
        using var source = EditTable(CreateFile(), table => table.Descendants(X14 + "conditionalFormat").Single().SetAttributeValue("priority", 7));
        using var file = PackageEditor.Edit(source, SheetPath, sheet => sheet.Replace("priority=\"1\"", "priority=\"7\"").Replace(RuleId, hasRule ? RuleId.ToLowerInvariant() : "{" + Guid.NewGuid() + "}"));
        using var wb = new XLWorkbook(file);

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            var priorities = PackageEditor.Read(saved, TablePath).Descendants(X14 + "conditionalFormat").Select(format => format.Attribute("priority")!.Value);
            Assert.AreEqual(hasRule ? "1" : string.Empty, string.Join(" ", priorities));
            Assert.AreEqual("1", PackageEditor.Read(saved, SheetPath).Descendants(X14 + "cfRule").Single().Attribute("priority")!.Value);
        }
    }

    /// <summary>
    /// The first edited value is in the data field <c>V2</c> and the column item <c>x</c>. The second one is in the data field
    /// <c>V1</c>.
    /// </summary>
    private static readonly TestCaseData[] ChangesOfValues = new (string Name, Action<IXLPivotTable> Change, string Edits, bool HasData)[]
    {
        ("no change", _ => { }, "-2:1 1:0; -2:0", true),
        ("no cell editing", pt => pt.EnableCellEditing = false, string.Empty, true),
        ("new row field", pt => pt.RowLabels.Add("Free"), "-2:1 1:0; -2:0", false),
        ("remove of a column field", pt => pt.ColumnLabels.Remove("Col"), "-2:0", false),
        ("remove of the first data field", pt => pt.Values.Remove("V1"), "-2:0 1:0", false),
        ("remove of the last data field", pt => pt.Values.Remove("V2"), "-2:0", false),
        ("new data field", pt => pt.Values.Add("Free"), "-2:1 1:0; -2:0", false),
        ("refresh of the cache", pt => pt.PivotCache.Refresh(), string.Empty, false),
    }.Select(data => new TestCaseData(data.Change, data.Edits, data.HasData).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(ChangesOfValues))]
    [Issue("321")]
    public void Extensions_with_values_stay_only_with_their_fields(Action<IXLPivotTable> change, string edits, bool hasData)
    {
        using var file = EditTable(CreateFile(), table =>
        {
            var definition = table.Descendants(X14 + "pivotTableDefinition").Single();
            definition.SetAttributeValue("enableEdit", "1");
            definition.AddFirst(
                new XElement(X14 + "pivotEdits", CreateEdit("-2:1", "1:0"), CreateEdit("-2:0")),
                new XElement(X14 + "pivotChanges", new XElement(X14 + "pivotChange", CreateEditedValue(), CreateTupleItems())));
            definition.Parent!.AddAfterSelf(new XElement(Main + "ext", new XAttribute("uri", CellDataUri), new XElement(X15 + "pivotTableData", new XAttribute("rowCount", 0), new XAttribute("columnCount", 0), new XAttribute("cacheId", 7))));
        });
        using var wb = new XLWorkbook(file);

        change(GetTable(wb));

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            var table = PackageEditor.Read(saved, TablePath);
            Assert.AreEqual(edits, string.Join(";", table.Descendants(X14 + "pivotEdit").Select(ReadReferences)).Trim());
            Assert.AreEqual(edits.Length > 0, table.Descendants(X14 + "pivotChange").Any());
            Assert.AreEqual(hasData, table.Descendants(X15 + "pivotTableData").Any());
        }

        // Only the element for the area is in the namespace of the extension.
        static XElement CreateEdit(params string[] references)
        {
            var area = CreateArea(references);
            area.Name = X14 + "pivotArea";
            return new XElement(X14 + "pivotEdit", new XElement(X14 + "userEdit", CreateEditedValue()), CreateTupleItems(), area);
        }

        static XElement CreateEditedValue() => new(X14 + "editValue", new XAttribute("valueType", "number"), 5);

        static XElement CreateTupleItems() => new(X14 + "tupleItems", new XElement(X14 + "tupleItem", "a"));
    }

    /// <summary>
    /// The flags for the items of a field don't change the meaning of a data field index.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Data_field_index_does_not_depend_on_the_flags_for_items([Values("cacheIndex", "byPosition", "relative")] string flag)
    {
        using var file = EditTable(CreateFile(), table =>
        {
            var area = table.Element(Main + "chartFormats")!.Elements().ElementAt(1).Element(Main + "pivotArea")!;
            var element = flag == "cacheIndex" ? area : area.Descendants(Main + "reference").Single();
            element.SetAttributeValue(flag, "1");
        });
        using var wb = new XLWorkbook(file);
        GetTable(wb).Values.Remove("V1");

        using var saved = PackageEditor.Save(wb);

        CollectionAssert.Contains(ReadContent(saved), "chart format 1: -2:0");
    }

    /// <summary>
    /// The position in an area is the position of a field on its axis. A refresh makes a new field, so the area is gone.
    /// </summary>
    [TestCase("axisRow", "0", false)]
    [TestCase("axisCol", "0", false)]
    [TestCase("axisCol", "1", true)]
    [Issue("323")]
    public void Refresh_removes_an_area_at_the_position_of_a_field(string axis, string position, bool isKept)
    {
        using var file = EditTable(CreateFile(), table =>
        {
            var area = table.Element(Main + "chartFormats")!.Elements().ElementAt(1).Element(Main + "pivotArea")!;
            area.SetAttributeValue("axis", axis);
            area.SetAttributeValue("fieldPosition", position);
        });
        using var wb = new XLWorkbook(file);
        GetTable(wb).PivotCache.Refresh();

        using var saved = PackageEditor.Save(wb);

        Assert.AreEqual(isKept, ReadContent(saved).Any(line => line.StartsWith("chart format 1:")));
    }

    /// <summary>
    /// The save doesn't write the sort by values for a field that moved to the filters. A copy of the pivot table must not get it.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Copy_has_no_sort_scope_that_the_original_does_not_have()
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        var pivotTable = GetTable(wb);
        pivotTable.RowLabels.Remove("Row");
        pivotTable.ReportFilters.Add("Row");

        pivotTable.Worksheet.CopyTo("Copy");

        using var saved = PackageEditor.Save(wb);
        foreach (var path in GetPaths(saved, "pivotTables/pivotTable"))
            Assert.IsFalse(ReadContent(saved, path).Any(line => line.StartsWith("sort of Row")));
    }

    /// <summary>
    /// A file can have a longer text than Excel permits. A copy keeps it.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Copy_keeps_a_long_alternative_text()
    {
        var text = new string('a', 2001);
        using var file = EditTable(CreateFile(), table =>
        {
            var definition = table.Descendants(X14 + "pivotTableDefinition").Single();
            definition.SetAttributeValue("altText", text);
            definition.SetAttributeValue("altTextSummary", text);
        });
        using var wb = new XLWorkbook(file);

        var copy = wb.Worksheet("P").CopyTo("Copy").PivotTables.Single();

        Assert.AreEqual(text, copy.Title);
        Assert.AreEqual(text, copy.Description);
    }

    /// <summary>
    /// The root element of a file from Excel declares the prefixes. An attribute such as <c>xr:uid</c> needs the attribute
    /// <c>mc:Ignorable</c> of the root element, and the save doesn't write it.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Filter_does_not_depend_on_the_namespaces_of_the_root()
    {
        const string alternateContent =
            "<mc:AlternateContent><mc:Choice Requires=\"x14\"><filter val=\"k\"/></mc:Choice><mc:Fallback><filter val=\"j\"/></mc:Fallback></mc:AlternateContent>";
        using var source = CreateFile();
        using var file = PackageEditor.Edit(source, TablePath, table => table
            .Replace("<pivotTableDefinition ", "<pivotTableDefinition xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" mc:Ignorable=\"xr\" ")
            .Replace("<autoFilter ref=\"A1\">", "<autoFilter ref=\"A1\" xr:uid=\"{00000000-0001-0000-0000-000000000000}\">")
            .Replace("<filter val=\"k\" />", alternateContent)
            .Replace("</chartFormats>", "<!-- text --></chartFormats>")
            .Replace("<extLst>", "<extLst><!-- text -->"));
        using var wb = new XLWorkbook(file);

        using var saved = PackageEditor.Save(wb);

        var filters = PackageEditor.Read(saved, TablePath).Element(Main + "filters")!;
        var choices = filters.Descendants(XName.Get("Choice", "http://schemas.openxmlformats.org/markup-compatibility/2006")).ToList();
        Assert.AreEqual(3, choices.Count);
        Assert.IsTrue(choices.All(choice => choice.GetNamespaceOfPrefix("x14") == X14));
        Assert.IsFalse(filters.Descendants().Attributes().Any(attribute => attribute.Name.LocalName == "uid"));
        CollectionAssert.AreEqual(Content, ReadContent(saved));
    }

    /// <summary>
    /// A file can have references that ClosedXML doesn't resolve. A save without a change doesn't change them.
    /// </summary>
    [TestCase("<pivotArea field=\"-2\" axis=\"axisValues\" fieldPosition=\"1\" />")]
    [TestCase("<pivotArea field=\"2\" type=\"button\" axis=\"axisPage\" fieldPosition=\"0\" />")]
    [TestCase("<pivotArea field=\"0\" type=\"button\" axis=\"axisRow\" fieldPosition=\"0\" />")]
    [TestCase("<pivotArea axis=\"axisRow\" fieldPosition=\"9\" />")]
    [TestCase("<pivotArea><references count=\"1\"><reference count=\"0\" /></references></pivotArea>")]
    [TestCase("<pivotArea><references count=\"1\"><reference field=\"0\" count=\"0\" defaultSubtotal=\"1\" /></references></pivotArea>")]
    [TestCase("<pivotArea><references count=\"1\"><reference field=\"0\" count=\"1\"><x v=\"1048832\" /></reference></references></pivotArea>")]
    [TestCase("<pivotArea><references count=\"1\"><reference field=\"99\" count=\"1\"><x v=\"0\" /></reference></references></pivotArea>")]
    [TestCase("<pivotArea><references count=\"1\"><reference field=\"4294967294\" count=\"1\"><x v=\"5\" /></reference></references></pivotArea>")]
    [TestCase("<pivotArea><references count=\"1\"><reference field=\"0\" count=\"1\" byPosition=\"1\"><x v=\"0\" /></reference></references></pivotArea>")]
    [TestCase("<pivotArea cacheIndex=\"1\"><references count=\"1\"><reference field=\"0\" count=\"1\"><x v=\"1\" /></reference></references></pivotArea>")]
    [Issue("321")]
    public void Pivot_area_stays_without_a_change(string pivotArea)
    {
        var area = XElement.Parse(pivotArea.Replace("<pivotArea", $"<pivotArea xmlns=\"{Main}\""));
        using var file = EditTable(CreateFile(), table => table.Element(Main + "chartFormats")!.Elements().First().Element(Main + "pivotArea")!.ReplaceWith(area));
        var expected = ReadTable(file);
        using var wb = new XLWorkbook(file);

        using var saved = PackageEditor.Save(wb);

        Assert.AreEqual(expected, ReadTable(saved));
    }

    /// <summary>
    /// The default of the attribute <c>iMeasureFld</c> is the first data field.
    /// </summary>
    [Test]
    [Issue("321")]
    public void Value_filter_without_a_data_field_index_uses_the_first_data_field([Values("V1", "V2")] string removedField)
    {
        using var file = EditTable(CreateFile(), table => table.Descendants(Main + "filter").Attributes("iMeasureFld").Remove());
        using var wb = new XLWorkbook(file);

        GetTable(wb).Values.Remove(removedField);

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(removedField == "V2", ReadContent(saved).Contains("filter 2 of Col by 0"));
    }

    private static XLPivotTable GetTable(XLWorkbook workbook) => (XLPivotTable)workbook.Worksheet("P").PivotTables.Single();

    /// <summary>
    /// Create a file with a pivot table. <c>Row</c> is on the rows, <c>Col</c> and the values are on the columns, <c>Page</c> is a
    /// filter, and <c>V1</c> and <c>V2</c> are the data fields. The items of <c>Row</c> are not in the order of the cache.
    /// </summary>
    private static MemoryStream CreateFile()
    {
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").InsertData(new object[]
        {
            new object[] { "Row", "Col", "Page", "V1", "V2", "Free" },
            new object[] { "k", "x", "p1", 1, 2, 3 },
            new object[] { "j", "y", "p2", 4, 5, 6 },
        });
        var pivotTable = wb.AddWorksheet("P").PivotTables.Add("PT", wb.Worksheet("P").Cell("B4"), data.Range("A1:F3"));
        pivotTable.RowLabels.Add("Row").SetSort(XLPivotSortType.Descending).SetRepeatItemLabels();
        pivotTable.ColumnLabels.Add("Col").SetSort(XLPivotSortType.Ascending);
        pivotTable.ReportFilters.Add("Page");
        pivotTable.Values.Add("V1");
        pivotTable.Values.Add("V2").SetBaseFieldName("Row");
        pivotTable.Title = "Title";
        pivotTable.Description = "Description";

        XNamespace excel = "http://schemas.microsoft.com/office/excel/2006/main";
        var stream = EditPart(PackageEditor.Save(wb), SheetPath, sheet => sheet.Add(new XElement(Main + "extLst",
            new XElement(Main + "ext", new XAttribute("uri", "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"),
                new XElement(X14 + "conditionalFormattings",
                    new XElement(X14 + "conditionalFormatting", new XAttribute("pivot", "1"),
                        new XElement(X14 + "cfRule", new XAttribute("type", "expression"), new XAttribute("priority", "1"), new XAttribute("id", RuleId), new XElement(excel + "f", "TRUE")),
                        new XElement(excel + "sqref", "C6")))))));
        return EditTable(stream, AddContent);
    }

    private static void AddContent(XElement table)
    {
        // A load doesn't set the position of the 'data' field at the end of its axis.
        table.Attribute("dataPosition")!.Remove();
        var fields = table.Element(Main + "pivotFields")!.Elements().ToList();
        var rowItems = fields[0].Element(Main + "items")!.Elements().ToList();
        rowItems[0].SetAttributeValue("x", 1);
        rowItems[1].SetAttributeValue("x", 0);
        fields[0].Element(Main + "items")!.AddAfterSelf(new XElement(Main + "autoSortScope", CreateArea("-2:1")));
        fields[0].Descendants(X14 + "pivotField").Single().SetAttributeValue("ignore", "0");
        fields[0].SetAttributeValue("autoShow", "1");
        fields[0].Attribute("sortType")!.Remove();
        fields[0].Add(new XAttribute("sortType", "descending"), new XAttribute("rankBy", "1"));
        fields[1].Element(Main + "items")!.AddAfterSelf(new XElement(Main + "autoSortScope", CreateArea("-2:0", "0:1")));
        fields[1].SetAttributeValue("measureFilter", "1");

        table.Element(Main + "dataFields")!.Elements().Last().Add(new XElement(Main + "extLst",
            new XElement(Main + "ext", new XAttribute("uri", "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}"),
                new XElement(X14 + "dataField", new XAttribute("pivotShowAs", "rankDescending")))));

        var columnButton = new XElement(Main + "pivotArea", new XAttribute("field", "-2"), new XAttribute("type", "button"), new XAttribute("axis", "axisCol"), new XAttribute("fieldPosition", "1"));
        table.Element(Main + "pivotTableStyleInfo")!.AddBeforeSelf(
            CreateList("chartFormats", new[] { CreateArea("-2:0", "1:0"), CreateArea("-2:1"), columnButton, new XElement(Main + "pivotArea", new XAttribute("type", "all")) }
                .Select((area, index) => new XElement(Main + "chartFormat", new XAttribute("chart", "0"), new XAttribute("format", index), new XAttribute("series", "1"), area))),
            CreateList("pivotHierarchies", [new XElement(Main + "pivotHierarchy", new XAttribute("dragToData", "1"))]));
        table.Element(Main + "pivotTableStyleInfo")!.AddAfterSelf(
            CreateList("filters",
            [
                CreateFilter(1, 0, "captionEqual"),
                CreateFilter(2, 1, "valueGreaterThan", new XAttribute("iMeasureFld", "1")),
                CreateFilter(3, 2, "captionEqual"),
            ]),
            CreateList("rowHierarchiesUsage", [new XElement(Main + "rowHierarchyUsage", new XAttribute("hierarchyUsage", "0"))]),
            CreateList("colHierarchiesUsage", [new XElement(Main + "colHierarchyUsage", new XAttribute("hierarchyUsage", "-2"))]));

        var definition = table.Element(Main + "extLst")!.Descendants(X14 + "pivotTableDefinition").Single();
        definition.SetAttributeValue("fillDownLabelsDefault", "1");
        definition.Add(new XElement(X14 + "conditionalFormats", new XAttribute("count", "1"),
            new XElement(X14 + "conditionalFormat", new XAttribute("priority", "1"), new XAttribute("id", RuleId), CreateList("pivotAreas", [CreateArea("-2:0")]))));
        XNamespace defaults = "http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout";
        table.Element(Main + "extLst")!.Add(
            new XElement(Main + "ext", new XAttribute("uri", DefaultsUri), new XElement(defaults + "pivotTableDefinition16", new XAttribute("EnabledSubtotalsDefault", "0"))),
            new XElement(Main + "ext", new XAttribute("uri", UnknownUri), new XElement(XName.Get("unknown", "urn:unknown"), "text")));

        static XElement CreateFilter(int id, int field, string type, params XAttribute[] attributes)
        {
            return new XElement(Main + "filter", new XAttribute("fld", field), new XAttribute("type", type), new XAttribute("evalOrder", "-1"), new XAttribute("id", id), attributes,
                new XElement(Main + "autoFilter", new XAttribute("ref", "A1"),
                    new XElement(Main + "filterColumn", new XAttribute("colId", "0"), new XElement(Main + "filters", new XElement(Main + "filter", new XAttribute("val", "k"))))));
        }
    }

    private static XElement CreateList(string name, IEnumerable<XElement> items)
    {
        var elements = items.ToList();
        return new XElement(Main + name, new XAttribute("count", elements.Count), elements);
    }

    private static XElement CreateArea(params string[] references)
    {
        return new XElement(Main + "pivotArea", new XAttribute("dataOnly", "0"), new XAttribute("outline", "0"), new XAttribute("fieldPosition", "0"),
            CreateList("references", references.Select(reference => reference.Split(':')).Select(parts =>
                new XElement(Main + "reference", new XAttribute("field", parts[0] == "-2" ? "4294967294" : parts[0]), new XAttribute("count", "1"), new XAttribute("selected", "0"),
                    new XElement(Main + "x", new XAttribute("v", parts[1]))))));
    }

    private static string ReadReferences(XElement element)
    {
        return string.Concat(element.Descendants(Main + "reference").Select(reference =>
            $" {reference.Attribute("field")!.Value.Replace("4294967294", "-2")}:{string.Join(",", reference.Elements(Main + "x").Select(item => item.Attribute("v")!.Value))}"));
    }

    private static MemoryStream EditTable(MemoryStream stream, Action<XElement> change) => EditPart(stream, TablePath, change);

    private static MemoryStream EditPart(MemoryStream stream, string path, Action<XElement> change)
    {
        return PackageEditor.Edit(stream, path, text =>
        {
            var element = XElement.Parse(text);
            change(element);
            return element.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        });
    }

    private static List<string> GetPaths(MemoryStream stream, string path)
    {
        using var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true);
        return archive.Entries.Select(entry => entry.FullName).Where(name => name.StartsWith("xl/" + path) || name.StartsWith("xl/drawings/" + path) || name.StartsWith("xl/worksheets/" + path)).ToList();
    }

    /// <summary>
    /// Read the part without the namespace declarations. They can be on different elements.
    /// </summary>
    private static string ReadTable(MemoryStream stream)
    {
        var table = PackageEditor.Read(stream, TablePath);
        foreach (var element in table.DescendantsAndSelf().ToList())
        {
            element.Name = element.Name.LocalName;
            element.ReplaceAttributes(element.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration).OrderBy(attribute => attribute.Name.LocalName).ToArray<object>());
        }

        return table.ToString();
    }

    private static List<string> ReadContent(MemoryStream stream, string path = TablePath)
    {
        string[] names = ["Row", "Col", "Page", "V1", "V2", "Free"];
        var table = PackageEditor.Read(stream, path);
        var fields = table.Descendants(Main + "pivotField").ToList();
        var content = new List<string>();
        for (var i = 0; i < fields.Count; i++)
        {
            if (fields[i].Element(Main + "autoSortScope") is { } scope)
                content.Add($"sort of {names[i]} by{ReadReferences(scope)}");
        }

        for (var i = 0; i < fields.Count; i++)
        {
            if (fields[i].Attribute("rankBy") is { } rank)
                content.Add($"rank of {names[i]} by {rank.Value}");

            Assert.AreEqual(fields[i].Attribute("rankBy") is not null, fields[i].Attribute("autoShow") is not null);
            if (fields[i].Attribute("measureFilter") is not null)
                content.Add($"measure filter of {names[i]}");
        }

        foreach (var format in ReadList("chartFormats"))
            content.Add($"chart format {format.Attribute("format")!.Value}:{ReadReferences(format)}{ReadPosition(format)}");

        if (table.Element(Main + "pivotHierarchies") is not null)
            content.Add("pivotHierarchies");

        foreach (var filter in ReadList("filters"))
            content.Add($"filter {filter.Attribute("id")!.Value} of {names[(int)filter.Attribute("fld")!]}{(filter.Attribute("iMeasureFld") is { } dataField ? " by " + dataField.Value : string.Empty)}");

        content.AddRange(new[] { "rowHierarchiesUsage", "colHierarchiesUsage" }.Where(name => table.Element(Main + name) is not null));
        content.AddRange(table.Descendants(Main + "dataField")
            .Where(dataField => dataField.Descendants(X14 + "dataField").Any())
            .Select(dataField => $"{names[(int)dataField.Attribute("fld")!]} as {dataField.Descendants(X14 + "dataField").Single().Attribute("pivotShowAs")!.Value}"));
        content.AddRange(table.Element(Main + "extLst")!.Elements().Skip(1).Select(extension => "ext " + extension.Attribute("uri")!.Value));
        return content;

        List<XElement> ReadList(string name)
        {
            if (table.Element(Main + name) is not { } list)
                return [];

            Assert.AreEqual(list.Elements().Count(), (int)list.Attribute("count")!);
            return list.Elements().ToList();
        }

        static string ReadPosition(XElement element)
        {
            var area = element.Element(Main + "pivotArea")!;
            return area.Attribute("axis") is { } axis ? $" at {axis.Value} {area.Attribute("fieldPosition")!.Value}" : string.Empty;
        }
    }
}
