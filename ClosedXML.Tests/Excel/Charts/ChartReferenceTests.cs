using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Charts;

/// <summary>
/// ClosedXML has no model of the charts of a loaded file, but the save must update their references. A reference has the same rules as
/// the formula of a defined name.
/// </summary>
[TestFixture]
public class ChartReferenceTests
{
    private const string Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string Chart2012 = "http://schemas.microsoft.com/office/drawing/2012/chart";
    private const string ChartEx = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    private const string Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>
    /// The change, and the formulas of the title, the categories and the values of a series.
    /// </summary>
    private static readonly TestCaseData[] Changes = new (string Name, Action<XLWorkbook> Change, string Title, string Categories, string Values)[]
    {
        ("new cell value", wb => wb.Worksheet("Data").Cell("B2").Value = 7, "Data!$B$1", "Data!$A$2:$A$4", "Data!$B$2:$B$4"),
        ("rename", wb => wb.Worksheet("Data").Name = "It's new", "'It''s new'!$B$1", "'It''s new'!$A$2:$A$4", "'It''s new'!$B$2:$B$4"),
        ("two renames", wb =>
        {
            wb.Worksheet("Data").Name = "X";
            wb.Worksheet("X").Name = "Y";
        }, "Y!$B$1", "Y!$A$2:$A$4", "Y!$B$2:$B$4"),
        ("rename of a different sheet", wb => wb.Worksheet("Other").Name = "X", "Data!$B$1", "Data!$A$2:$A$4", "Data!$B$2:$B$4"),
        ("exchange of two names", wb =>
        {
            wb.Worksheet("Data").Name = "X";
            wb.Worksheet("Other").Name = "Data";
            wb.Worksheet("X").Name = "Other";
        }, "Other!$B$1", "Other!$A$2:$A$4", "Other!$B$2:$B$4"),
        ("insert of rows", wb => wb.Worksheet("Data").Row(3).InsertRowsAbove(2), "Data!$B$1", "Data!$A$2:$A$6", "Data!$B$2:$B$6"),
        ("insert of a column", wb => wb.Worksheet("Data").Column(2).InsertColumnsBefore(1), "Data!$C$1", "Data!$A$2:$A$4", "Data!$C$2:$C$4"),
        ("insert of cells", wb => wb.Worksheet("Data").Range("B2:B2").InsertRowsAbove(1), "Data!$B$1", "Data!$A$2:$A$4", "Data!$B$3:$B$5"),
        ("delete of a row", wb => wb.Worksheet("Data").Row(1).Delete(), "#REF!", "Data!$A$1:$A$3", "Data!$B$1:$B$3"),
        ("delete of a column", wb => wb.Worksheet("Data").Column(1).Delete(), "Data!$A$1", "#REF!", "Data!$A$2:$A$4"),
        ("change of the cells of a different sheet", wb => wb.Worksheet("Other").Row(1).Delete(), "Data!$B$1", "Data!$A$2:$A$4", "Data!$B$2:$B$4"),
        ("insert, rename and delete", wb =>
        {
            var ws = wb.Worksheet("Data");
            ws.Row(1).InsertRowsAbove(1);
            ws.Name = "X";
            ws.Column(1).Delete();
            wb.AddWorksheet("Data").Row(1).InsertRowsAbove(1);
        }, "X!$A$2", "#REF!", "X!$A$3:$A$5"),
        ("delete of the sheet", wb => wb.Worksheet("Data").Delete(), "#REF!", "#REF!", "#REF!"),
        ("new sheet with the name of the deleted sheet", wb =>
        {
            wb.Worksheet("Data").Delete();
            wb.AddWorksheet("Data");
        }, "#REF!", "#REF!", "#REF!"),
        ("delete of a different sheet", wb => wb.Worksheet("Third").Delete(), "Data!$B$1", "Data!$A$2:$A$4", "Data!$B$2:$B$4"),
    }.Select(data => new TestCaseData(data.Change, data.Title, data.Categories, data.Values).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(Changes))]
    [Issue("274")]
    public void Reference_of_a_chart_follows_its_cells(Action<XLWorkbook> change, string title, string categories, string values)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        string[] expected = [title, categories, values, values];

        change(wb);

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            AssertFormulas(saved, expected);
            using var loaded = new XLWorkbook(saved);
            loaded.AddWorksheet("New");
            using var savedAfterLoad = PackageEditor.Save(loaded);
            AssertFormulas(savedAfterLoad, expected);
        }

        static void AssertFormulas(MemoryStream stream, string[] expected)
        {
            Assert.AreEqual(3, ReadCharts(stream).Count);
            foreach (var chart in ReadCharts(stream))
                CollectionAssert.AreEqual(expected, ReadFormulas(chart), chart.Name.NamespaceName);
        }
    }

    /// <summary>
    /// Excel uses a hidden defined name in a chart of the type <c>cx</c>. The name has the reference.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Name_in_a_chart_stays_and_its_reference_changes()
    {
        using var file = CreateFile(formulas: ["_xlchart.v1.0", "[0]!Range", "[1]Data!$B$1", "Data!Range"], names: new() { ["_xlchart.v1.0"] = "Data!$B$1" });
        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Name = "New";
        wb.Worksheet("New").Row(1).InsertRowsAbove(1);

        using var saved = PackageEditor.Save(wb);
        foreach (var chart in ReadCharts(saved))
            CollectionAssert.AreEqual(new[] { "_xlchart.v1.0", "[0]!Range", "[1]Data!$B$1", "New!Range" }, ReadFormulas(chart));

        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual("New!$B$2", loaded.DefinedName("_xlchart.v1.0").RefersTo);
    }

    /// <summary>
    /// The user can select a series from many areas and sheets. A text that is not a formula must not stop the save.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Each_reference_of_a_formula_changes()
    {
        using var file = CreateFile(formulas: ["(Data!$A$1,Other!$A$1,Data!$A$3)", "Data:Other!$A$2", "Data!$A$1 + (", " = Data!$A$3"]);
        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Row(1).Delete();
        wb.Worksheet("Data").Name = "New";

        using var saved = PackageEditor.Save(wb);
        foreach (var chart in ReadCharts(saved))
            CollectionAssert.AreEqual(new[] { "(#REF!,Other!$A$1,New!$A$2)", "New:Other!$A$2", "Data!$A$1 + (", "=New!$A$2" }, ReadFormulas(chart));
    }

    [Test]
    [Issue("274")]
    public void Range_of_sheets_and_structured_reference_of_a_chart_change_after_a_delete_of_the_sheet()
    {
        using var file = CreateFile(formulas: ["Data:Third!$A$2", "Data:Other!$A$2", "Items[a]", "SUM(Other!$A$1)"]);
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet("Data").Cell("F1").InsertTable(new[] { new { a = 1 } }, "Items");
        Assert.AreEqual("a", table.Field(0).Name);
        CollectionAssert.AreEqual(new[] { "Data", "Other", "Third" }, wb.Worksheets.Take(3).Select(ws => ws.Name));

        wb.Worksheet("Data").Delete();

        using var saved = PackageEditor.Save(wb);
        foreach (var chart in ReadCharts(saved))
            CollectionAssert.AreEqual(new[] { "Other:Third!$A$2", "Other!$A$2", "#REF!", "SUM(Other!$A$1)" }, ReadFormulas(chart));
    }

    /// <summary>
    /// No result of Excel is recorded for a chart. The formulas of the cells have the same rule.
    /// </summary>
    [Test]
    public void Chart_follows_a_move_of_a_sheet_and_a_new_name_of_a_defined_name()
    {
        using var file = CreateFile(formulas: ["Data:Other!$A$2", "[0]!Range", "Data!Range", "Data!Range"], names: new() { ["Range"] = "Data!$B$1" });
        using var wb = new XLWorkbook(file);

        wb.Worksheet("Data").Position = 2;
        wb.DefinedName("Range").Name = "New";
        wb.Worksheet("Data").Name = "Moved";

        using var saved = PackageEditor.Save(wb);
        foreach (var chart in ReadCharts(saved))
            CollectionAssert.AreEqual(new[] { "Other!$A$2", "[0]!New", "Moved!New", "Moved!New" }, ReadFormulas(chart));
    }

    [TestCase("rename of the sheet", "[Book 1.xlsx]P!Pivot", "[Book 1.xlsx]It's new!Pivot")]
    [TestCase("rename of the sheet", "'[Book 1.xlsx]P'!Pivot", "'[Book 1.xlsx]It''s new'!Pivot")]
    [TestCase("rename of the sheet", "[Book 1.xlsx]'p'!Pivot", "[Book 1.xlsx]'It''s new'!Pivot")]
    [TestCase("rename of the sheet", "P!Pivot", "It's new!Pivot")]
    [TestCase("rename of the sheet", "[Book 1.xlsx]Data!Pivot", "[Book 1.xlsx]Data!Pivot")]
    [TestCase("rename of the sheet", "Pivot", "Pivot")]
    [TestCase("rename of the pivot table", "[Book 1.xlsx]P!pivot", "[Book 1.xlsx]P!New pivot")]
    [TestCase("rename of the pivot table", "[Book 1.xlsx]P!Second", "[Book 1.xlsx]P!Second")]
    [TestCase("rename of the pivot table", "[Book 1.xlsx]Data!Pivot", "[Book 1.xlsx]Data!Pivot")]
    [TestCase("change of case", "[Book 1.xlsx]P!Pivot", "[Book 1.xlsx]P!PIVOT")]
    [TestCase("both renames", "[Book 1.xlsx]P!Pivot", "[Book 1.xlsx]X!Y")]
    [TestCase("delete of the pivot table", "[Book 1.xlsx]P!Pivot", null)]
    [TestCase("delete of the pivot table", "[Book 1.xlsx]P!Second", "[Book 1.xlsx]P!Second")]
    [TestCase("delete of all pivot tables", "[Book 1.xlsx]P!Second", null)]
    [TestCase("delete of the sheet", "[Book 1.xlsx]P!Pivot", null)]
    [TestCase("delete of the sheet", "[Book 1.xlsx]Data!Pivot", "[Book 1.xlsx]Data!Pivot")]
    [TestCase("insert of a row", "[Book 1.xlsx]P!Pivot", "[Book 1.xlsx]P!Pivot")]
    [Issue("274")]
    public void Pivot_chart_follows_its_pivot_table(string change, string name, string expected)
    {
        using var file = CreateFile(pivotSource: name);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("P");
        var pivotTables = ws.PivotTables;
        switch (change)
        {
            case "rename of the sheet":
                ws.Name = "It's new";
                break;
            case "rename of the pivot table":
                pivotTables.PivotTable("Pivot").Name = "New pivot";
                break;
            case "change of case":
                pivotTables.PivotTable("Pivot").Name = "PIVOT";
                break;
            case "both renames":
                pivotTables.PivotTable("Pivot").Name = "Y";
                ws.Name = "X";
                break;
            case "delete of the pivot table":
                pivotTables.Delete("Pivot");
                pivotTables.Add("Pivot", ws.Cell("A40"), wb.Worksheet("Data").Range("A1:B4"));
                break;
            case "delete of all pivot tables":
                pivotTables.DeleteAll();
                break;
            case "delete of the sheet":
                ws.Delete();
                break;
            case "insert of a row":
                ws.Row(1).InsertRowsAbove(1);
                break;
        }

        for (var i = 0; i < 2; i++)
        {
            using var saved = PackageEditor.Save(wb);
            foreach (var chart in ReadCharts(saved).Where(chart => chart.Name.NamespaceName == Chart))
                Assert.AreEqual(expected, chart.Element(XName.Get("pivotSource", Chart))?.Element(XName.Get("name", Chart))!.Value);
        }
    }

    /// <summary>
    /// The name of a pivot table and the name of a sheet can have an exclamation mark. After a save, the file has the new name.
    /// </summary>
    [TestCase("[Book 1.xlsx]P!Pivot", "Sales!2024", "X", "[Book 1.xlsx]X!Sales!2024")]
    [TestCase("'[Book 1.xlsx]P'!Pivot", "Sales!2024", "It's", "'[Book 1.xlsx]It''s'!Sales!2024")]
    [TestCase("[Book 1.xlsx]P!Pivot", "Sales", "A!B", "[Book 1.xlsx]A!B!Sales")]
    [TestCase("[Book 1.xlsx]'P'!Pivot", "Sales!2024", "A!B", "[Book 1.xlsx]'A!B'!Sales!2024")]
    [Issue("274")]
    public void Pivot_chart_follows_a_name_with_an_exclamation_mark(string source, string pivotTableName, string sheetName, string expected)
    {
        using var file = CreateFile(pivotSource: source);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("P");

        ws.PivotTables.PivotTable("Pivot").Name = pivotTableName;
        ws.Name = "First";
        wb.Save();
        ws.Name = sheetName;
        wb.Save();
        AssertSource(expected);

        ws.PivotTables.PivotTable(pivotTableName).Name = "New";
        wb.Save();
        AssertSource(expected[..^pivotTableName.Length] + "New");

        ws.PivotTables.Delete("New");
        wb.Save();
        AssertSource(null);

        void AssertSource(string name)
        {
            foreach (var chart in ReadCharts(file).Where(chart => chart.Name.NamespaceName == Chart))
                Assert.AreEqual(name, chart.Element(XName.Get("pivotSource", Chart))?.Element(XName.Get("name", Chart))!.Value);
        }
    }

    /// <summary>
    /// The user can keep a deleted sheet and change its pivot tables. A chart can refer to a new sheet with the same name.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Pivot_table_of_a_deleted_sheet_does_not_change_a_chart([Values] bool isRename)
    {
        using var file = CreateFile(pivotSource: "[Book 1.xlsx]P!Pivot");
        using var wb = new XLWorkbook(file);
        var deleted = wb.AddWorksheet("X");
        deleted.PivotTables.Add("Pivot", deleted.Cell("D10"), wb.Worksheet("Data").Range("A1:B4"));
        deleted.Delete();
        wb.Worksheet("P").Name = "X";
        wb.Save();

        if (isRename)
            deleted.PivotTables.PivotTable("Pivot").Name = "New";
        else
            deleted.PivotTables.DeleteAll();

        using var saved = PackageEditor.Save(wb);
        foreach (var chart in ReadCharts(saved).Where(chart => chart.Name.NamespaceName == Chart))
            Assert.AreEqual("[Book 1.xlsx]X!Pivot", chart.Element(XName.Get("pivotSource", Chart))?.Element(XName.Get("name", Chart))!.Value);
    }

    /// <summary>
    /// A new name that differs only in its case must not change the collection of the pivot tables, because a loop over it can set the
    /// name.
    /// </summary>
    [Test]
    public void Loop_over_the_pivot_tables_can_change_the_case_of_their_names()
    {
        using var file = CreateFile(pivotSource: "[Book 1.xlsx]P!Pivot");
        using var wb = new XLWorkbook(file);
        var pivotTables = wb.Worksheet("P").PivotTables;

        foreach (var pivotTable in pivotTables)
            pivotTable.Name = pivotTable.Name.ToUpperInvariant();

        CollectionAssert.AreEqual(new[] { "PIVOT", "SECOND" }, pivotTables.Select(pivotTable => pivotTable.Name));
        Assert.AreEqual("PIVOT", pivotTables.PivotTable("Pivot").Name);
    }

    [Test]
    [Issue("274")]
    public void Failed_save_does_not_change_the_next_save([Values] bool isFailedInPlace)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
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

        for (var row = 2; row < 4; row++)
        {
            wb.Save(validate: true);
            foreach (var chart in ReadCharts(file))
                Assert.AreEqual($"Data!$B${row}", ReadFormulas(chart)[0]);

            wb.Worksheet("Data").Row(1).InsertRowsAbove(1);
        }
    }

    /// <summary>
    /// The validation of a package fails after the write of the charts.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Failed_validation_does_not_change_the_next_save([Values] bool isFailedInPlace)
    {
        using var file = CreateFile(pivotSource: "[Book 1.xlsx]P!Pivot", style: "<c:style val='99'/>");
        using var wb = new XLWorkbook(file);
        wb.Worksheet("Data").Row(1).InsertRowsAbove(1);

        Assert.Throws<ApplicationException>(() =>
        {
            if (isFailedInPlace)
                wb.Save(validate: true);
            else
                PackageEditor.Save(wb).Dispose();
        });
        wb.Save();

        foreach (var chart in ReadCharts(file))
            Assert.AreEqual("Data!$B$2", ReadFormulas(chart)[0]);
    }

    [Test]
    [Issue("274")]
    public void Other_content_of_a_chart_stays()
    {
        using var file = CreateFile(style: "<!-- a\n comment --><c:style  val='2'/>");
        using var wb = new XLWorkbook(file);
        var original = ReadTexts(file);

        wb.Worksheet("Data").Cell("A1").Value = "x";
        using (var saved = PackageEditor.Save(wb, validate: false))
            CollectionAssert.AreEqual(original, ReadTexts(saved));

        wb.Worksheet("Data").Name = "New";
        using (var saved = PackageEditor.Save(wb))
        {
            CollectionAssert.AreEqual(
                original.Select(text => XElement.Parse(text.Replace("f>Data!", "f>New!"), System.Xml.Linq.LoadOptions.PreserveWhitespace).ToString()),
                ReadTexts(saved).Select(text => XElement.Parse(text, System.Xml.Linq.LoadOptions.PreserveWhitespace).ToString()));
        }
    }

    [Test]
    [Issue("274")]
    public void Chart_with_invalid_xml_stays()
    {
        using var file = CreateFile(style: "<c:style>");
        using var wb = new XLWorkbook(file);
        var original = ReadTexts(file);

        wb.Worksheet("Data").Name = "New";

        using var saved = PackageEditor.Save(wb, validate: false);
        CollectionAssert.AreEqual(original[..2], ReadTexts(saved)[..2]);
    }

    /// <summary>
    /// A copy of a sheet has no charts. The references of the charts of the original stay.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Copy_of_a_sheet_does_not_change_the_charts([Values] bool isSameWorkbook)
    {
        using var file = CreateFile();
        using var wb = new XLWorkbook(file);
        using var other = new XLWorkbook();

        var dataCopy = wb.Worksheet("Data").CopyTo(isSameWorkbook ? wb : other, "Data copy");
        wb.Worksheet("Other").CopyTo(isSameWorkbook ? wb : other, "Other copy");
        dataCopy.Row(1).Delete();

        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(3, ReadCharts(saved).Count);
        foreach (var chart in ReadCharts(saved))
            Assert.AreEqual("Data!$B$1", ReadFormulas(chart)[0]);

        using var savedOther = PackageEditor.Save(other.Worksheets.Count > 0 ? other : wb);
        Assert.AreEqual(isSameWorkbook ? 3 : 0, ReadCharts(savedOther).Count);
    }

    /// <summary>
    /// A new workbook from a template does not have the charts of the template. Thus it must not keep the changes until the end of its life.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Workbook_without_charts_keeps_no_changes()
    {
        using var file = CreateFile();
        using var temporaryFile = new TemporaryFile();
        File.WriteAllBytes(temporaryFile.Path, file.ToArray());
        using var template = XLWorkbook.OpenFromTemplate(temporaryFile.Path);
        using var created = new XLWorkbook();
        created.AddWorksheet("Data");
        using var wb = new XLWorkbook(file);
        foreach (var workbook in new[] { template, created, wb })
            workbook.Worksheet("Data").Row(1).InsertRowsAbove(1);

        Assert.IsFalse(template.DrawingReferences.HasChanges);
        Assert.IsFalse(created.DrawingReferences.HasChanges);
        Assert.IsTrue(wb.DrawingReferences.HasChanges);
        wb.Save();
        Assert.IsFalse(wb.DrawingReferences.HasChanges);
    }

    /// <summary>
    /// Excel wrote the file. The chart is on a chart sheet.
    /// </summary>
    [Test]
    [Issue("274")]
    public void Chart_sheet_of_excel_follows_a_rename()
    {
        using var stream = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\PivotTableReferenceFiles\ChartsheetAndPivotTable.xlsx"));
        using var wb = new XLWorkbook(stream);

        wb.Worksheet("Data").Name = "New name";

        // The validator refuses an element of the original file.
        using var saved = PackageEditor.Save(wb, validate: false);
        CollectionAssert.AreEqual(new[] { "'New name'!$B$1", "'New name'!$A$2:$A$3", "'New name'!$B$2:$B$3" }, ReadFormulas(ReadCharts(saved).Single()));
    }

    [Test]
    public void New_name_of_a_deleted_pivot_table_does_not_add_it_again()
    {
        using var file = CreateFile(pivotSource: "[Book 1.xlsx]P!Pivot");
        using var wb = new XLWorkbook(file);
        var pivotTables = wb.Worksheet("P").PivotTables;
        var pivotTable = pivotTables.PivotTable("Pivot");
        pivotTables.Delete("Pivot");

        pivotTable.Name = "New pivot";

        Assert.AreEqual("New pivot", pivotTable.Name);
        Assert.IsFalse(pivotTables.Contains("New pivot"));
    }

    /// <summary>
    /// Create a file with a chart on the sheet <c>Other</c>, a chart on a chart sheet, and a chart of the type <c>cx</c>.
    /// </summary>
    private static MemoryStream CreateFile(string[] formulas = null, string pivotSource = null, string style = "", Dictionary<string, string> names = null)
    {
        formulas ??= ["Data!$B$1", "Data!$A$2:$A$4", "Data!$B$2:$B$4", "Data!$B$2:$B$4"];
        using var wb = new XLWorkbook();
        var data = wb.AddWorksheet("Data");
        data.Cell("A1").InsertData(new object[] { new object[] { "Name", "Value" }, new object[] { "a", 1 }, new object[] { "b", 2 }, new object[] { "c", 3 } });
        wb.AddWorksheet("Other").Cell("A1").InsertData(new[] { 1, 2, 3 });
        wb.AddWorksheet("Third");
        foreach (var (name, formula) in names ?? [])
            ((XLDefinedNames)wb.DefinedNames).Add(name, formula, null, validateName: false, validateRangeAddress: false);

        if (pivotSource is not null)
        {
            var ws = wb.AddWorksheet("P");
            ws.PivotTables.Add("Pivot", ws.Cell("A3"), data.Range("A1:B4")).RowLabels.Add("Name");
            ws.PivotTables.Add("Second", ws.Cell("A20"), data.Range("A1:B4")).RowLabels.Add("Name");
        }

        var stream = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var workbookPart = document.WorkbookPart!;
            var sheets = workbookPart.Workbook.Sheets!;
            var otherSheet = sheets.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().Single(sheet => sheet.Name == "Other");
            var otherPart = (WorksheetPart)workbookPart.GetPartById(otherSheet.Id!);
            otherPart.Worksheet.AddChild(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = AddDrawing(otherPart, "<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{0}<xdr:clientData/></xdr:twoCellAnchor>") });
            Write(otherPart.DrawingsPart!.AddNewPart<ExtendedChartPart>(), CreateChartEx());

            var chartSheetPart = workbookPart.AddNewPart<ChartsheetPart>();
            chartSheetPart.Chartsheet = new DocumentFormat.OpenXml.Spreadsheet.Chartsheet(
                new DocumentFormat.OpenXml.Spreadsheet.ChartSheetViews(new DocumentFormat.OpenXml.Spreadsheet.ChartSheetView { WorkbookViewId = 0 }),
                new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = AddDrawing(chartSheetPart, "<xdr:absoluteAnchor><xdr:pos x='0' y='0'/><xdr:ext cx='900' cy='900'/>{0}<xdr:clientData/></xdr:absoluteAnchor>") });
            sheets.Append(new DocumentFormat.OpenXml.Spreadsheet.Sheet { Name = "Chart", SheetId = 100, Id = workbookPart.GetIdOfPart(chartSheetPart) });
        }

        stream.Position = 0;
        return stream;

        string AddDrawing(OpenXmlPart sheetPart, string anchor)
        {
            var drawingsPart = sheetPart.AddNewPart<DrawingsPart>();
            var chartPart = drawingsPart.AddNewPart<ChartPart>();
            Write(chartPart, CreateChart());
            var frame = $"<xdr:graphicFrame macro=''><xdr:nvGraphicFramePr><xdr:cNvPr id='2' name='Chart 1'/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x='0' y='0'/><a:ext cx='0' cy='0'/></xdr:xfrm><a:graphic><a:graphicData uri='{Chart}'><c:chart xmlns:c='{Chart}' r:id='{drawingsPart.GetIdOfPart(chartPart)}'/></a:graphicData></a:graphic></xdr:graphicFrame>";
            Write(drawingsPart, $"<xdr:wsDr xmlns:xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' xmlns:a='{Drawing}' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>{string.Format(anchor, frame)}</xdr:wsDr>");
            return sheetPart.GetIdOfPart(drawingsPart);
        }

        string CreateChart()
        {
            var source = pivotSource is null ? "" : $"<c:pivotSource><c:name>{pivotSource}</c:name><c:fmtId val='0'/></c:pivotSource>";
            return $"<c:chartSpace xmlns:c='{Chart}' xmlns:a='{Drawing}'>{style}{source}<c:chart><c:plotArea><c:layout/><c:pieChart><c:varyColors val='1'/>" +
                   $"<c:ser><c:idx val='0'/><c:order val='0'/><c:tx><c:strRef><c:f>{formulas[0]}</c:f></c:strRef></c:tx>" +
                   $"<c:cat><c:strRef><c:f>{formulas[1]}</c:f><c:strCache><c:ptCount val='1'/><c:pt idx='0'><c:v>Data!A1</c:v></c:pt></c:strCache></c:strRef></c:cat>" +
                   $"<c:val><c:numRef><c:f>{formulas[2]}</c:f></c:numRef></c:val>" +
                   $"<c:extLst><c:ext uri='{{02D57815-91ED-43cb-92C2-25804820EDAC}}' xmlns:c15='{Chart2012}'><c15:datalabelsRange><c15:f>{formulas[3]}</c15:f></c15:datalabelsRange></c:ext></c:extLst>" +
                   "</c:ser></c:pieChart></c:plotArea></c:chart></c:chartSpace>";
        }

        string CreateChartEx()
        {
            return $"<cx:chartSpace xmlns:cx='{ChartEx}'><cx:chartData><cx:data id='0'><cx:strDim type='cat'><cx:f>{formulas[0]}</cx:f><cx:nf>{formulas[1]}</cx:nf></cx:strDim><cx:numDim type='val'><cx:f>{formulas[2]}</cx:f></cx:numDim></cx:data></cx:chartData>" +
                   $"<cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId='funnel'><cx:tx><cx:txData><cx:f>{formulas[3]}</cx:f></cx:txData></cx:tx><cx:dataId val='0'/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>";
        }

        static void Write(OpenXmlPart part, string text)
        {
            using var writer = new StreamWriter(part.GetStream(FileMode.Create));
            writer.Write(text);
        }
    }

    private static string[] ReadTexts(MemoryStream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return document.WorkbookPart!.Parts
            .SelectMany(sheet => sheet.OpenXmlPart.GetPartsOfType<DrawingsPart>())
            .SelectMany(drawing => drawing.Parts)
            .Where(part => part.OpenXmlPart is ChartPart or ExtendedChartPart)
            .OrderBy(part => part.OpenXmlPart is ExtendedChartPart)
            .Select(part =>
            {
                using var reader = new StreamReader(part.OpenXmlPart.GetStream());
                return reader.ReadToEnd();
            }).ToArray();
    }

    private static List<XElement> ReadCharts(MemoryStream stream) => ReadTexts(stream).Select(XElement.Parse).ToList();

    private static List<string> ReadFormulas(XElement chart)
    {
        return chart.Descendants().Where(element => element.Name.LocalName is "f" or "nf").Select(element => element.Value).ToList();
    }
}
