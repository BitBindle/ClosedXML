using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Excel.Drawings;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The number of a different workbook in a formula, for example <c>[1]Sheet1!A1</c>, belongs to one workbook. A copy to a different
/// workbook must refer to the same file.
/// </summary>
[TestFixture]
[Issue("418")]
[SetCulture("en-US")]
public class ExternalLinkCopyTests
{
    private const string PathType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    private const string XmlStart = """<?xml version="1.0" encoding="utf-8"?>""";

    private static readonly Link BookA = new("a.xlsx", GetBook(
        """<definedName name="Rate" refersTo="='My Sheet'!$A$1"/><definedName name="Rate" refersTo="=Sheet1!$A$2" sheetId="0"/><definedName name="Bad" refersTo="=Sheet1!$A$1" sheetId="9"/>""",
        """
        <sheetData sheetId="0">
          <row r="1"><cell r="A1"><v>1.5</v></cell><cell r="B1" t="str"><v>x_x0001_</v></cell></row>
          <row r="2"><cell r="A2"><v>2</v></cell><cell r="B2" t="b"><v>1</v></cell><cell r="C2" t="b"><v>0</v></cell></row>
          <row r="3"><cell r="A3"><v>3</v></cell><cell r="B3" t="e"><v>#N/A</v></cell></row>
        </sheetData>
        <sheetData sheetId="1"><row r="1"><cell r="A1"><v>10</v></cell></row></sheetData>
        """));

    private static readonly Link Dde = new(null, """<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><ddeLink ddeService="a" ddeTopic="b" /></externalLink>""");

    private static readonly Link Ole = new("data.docx", """<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><oleLink xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" progId="Word.Document.12"><oleItems><oleItem name="'" /></oleItems></oleLink></externalLink>""", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject");

    private static readonly Link BookB = new("b.xlsx", GetBook(
        "",
        """<sheetData sheetId="0"><row r="1"><cell r="A1"><v>100</v></cell></row></sheetData>"""));

    [Test]
    public void Copy_to_new_workbook_adds_the_link()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").FormulaA1 = "SUM([1]Sheet1!A1:A3)&[1]Sheet1!B1&[1]Sheet1!B2&[1]Sheet1!C2&ISNA([1]Sheet1!B3)&[1]!Rate&[1]Sheet1!Rate";
        using var stream = new MemoryStream();
        using (var target = new XLWorkbook())
        {
            source.Worksheet(1).CopyTo(target);
            Assert.AreEqual("6.5x\u0001TRUEFALSETRUE102", target.Worksheet(1).Cell("A1").Value);
            target.SaveAs(stream, validate: true);

            // The next save has the link in its source.
            target.Save(validate: true);
        }

        CollectionAssert.AreEqual(new[] { "a.xlsx" }, GetPaths(stream));
        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual("6.5x\u0001TRUEFALSETRUE102", loaded.Worksheet(1).Cell("A1").Value);
    }

    [Test]
    public void Copied_formula_gets_the_number_that_the_target_has_for_the_file()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!A1";
        using var target = Load(BookB);
        var ws = target.Worksheet(1);
        ws.Cell("A1").FormulaA1 = "[1]Sheet1!A1";

        ws.Cell("B2").CopyFrom(source.Worksheet(1).Cell("A1"));

        Assert.AreEqual("[2]Sheet1!B2", ws.Cell("B2").FormulaA1);
        Assert.AreEqual(true, ws.Cell("B2").Value);
        Assert.AreEqual(100, ws.Cell("A1").Value);
        using var stream = new MemoryStream();
        target.SaveAs(stream, validate: true);
        CollectionAssert.AreEqual(new[] { "b.xlsx", "a.xlsx" }, GetPaths(stream));
    }

    [Test]
    public void Save_keeps_the_spaces_of_a_text()
    {
        using var source = Load(new Link("a.xlsx", GetBook("", """<sheetData sheetId="0"><row r="1"><cell r="A1" t="str"><v xml:space="preserve">  </v></cell></row></sheetData>""")));
        source.Worksheet(1).Cell("A1").FormulaA1 = "LEN([1]Sheet1!A1)";
        using var target = new XLWorkbook();
        source.Worksheet(1).CopyTo(target);

        using var loaded = Reload(target);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(2, loaded.Worksheet(1).Cell("A1").Value);
    }

    [TestCase("[1]Sheet1!A1", "[2]Sheet1!A1")]
    [TestCase("[1]Sheet1!$A1:B$3", "[2]Sheet1!$A1:B$3")]
    [TestCase("'[1]My Sheet'!A1", "'[2]My Sheet'!A1")]
    [TestCase("SUM([1]Sheet1:Unread!A1)", "SUM([2]Sheet1:Unread!A1)")]
    [TestCase("SUM('[1]Sheet1:My Sheet'!A1)", "SUM('[2]Sheet1:My Sheet'!A1)")]
    [TestCase("[1]!Rate", "[2]!Rate")]
    [TestCase("[1]Sheet1!Rate", "[2]Sheet1!Rate")]
    [TestCase("[1]!Fn(1, [1]Sheet1!A1)", "[2]!Fn(1, [2]Sheet1!A1)")]
    [TestCase("[1]Sheet1!Fn(1)", "[2]Sheet1!Fn(1)")]
    [TestCase("SUM([1]!Table1[[#Data],[A B]])", "SUM([2]!Table1[[#Data],[A B]])")]
    [TestCase("[0]!Rate + 1", "[0]!Rate + 1")]
    // The source has no such link.
    [TestCase("[2]Sheet1!A1", "[2]Sheet1!A1")]
    [TestCase("\"[1]\" & A1", "\"[1]\" & A1")]
    public void Copy_changes_the_number_in_each_kind_of_reference(string formula, string expected)
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("C3").FormulaA1 = formula;
        using var target = Load(BookB);

        target.Worksheet(1).Cell("C3").CopyFrom(source.Worksheet(1).Cell("C3"));

        Assert.AreEqual(expected, target.Worksheet(1).Cell("C3").FormulaA1);
    }

    [Test]
    public void Copy_in_the_same_workbook_keeps_the_number()
    {
        using var wb = Load(BookA, BookA);
        var ws = wb.Worksheet(1);
        ws.Cell("A1").FormulaA1 = "[2]Sheet1!A1";

        ws.Cell("A2").CopyFrom(ws.Cell("A1"));
        var copy = ws.CopyTo("Copy");

        Assert.AreEqual("[2]Sheet1!A2", ws.Cell("A2").FormulaA1);
        Assert.AreEqual("[2]Sheet1!A2", copy.Cell("A2").FormulaA1);
    }

    [Test]
    public void Copy_changes_the_number_in_each_formula_of_a_sheet()
    {
        using var source = Load(BookA);
        var ws = source.Worksheet(1);
        ws.Range("A1:A3").FormulaArrayA1 = "[1]Sheet1!A1:A3";
        ws.Cell("B1").SetDynamicFormulaA1("[1]Sheet1!A1:A2");
        ws.DefinedNames.Add("Extern", "[1]Sheet1!$A$1");
        ws.Range("C1:C3").AddConditionalFormat().WhenIsTrue("C1>[1]Sheet1!$A$1").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("D1:D3").CreateDataValidation().WholeNumber.Between("[1]Sheet1!$A$1", "=[1]Sheet1!$A$3");
        ((XLSparklineGroup)ws.SparklineGroups.Add("E1:E2", "A1:C2")).SetSparkline(Point.Parse("E1"), "[1]Sheet1!A1:C1");
        ws.Cell("F1").Value = "Id";
        ws.Cell("G1").Value = "Value";
        var table = ws.Range("F1:G3").CreateTable("Data");
        table.Field("Value").DataCells.ForEach(cell => cell.FormulaA1 = "[1]Sheet1!$A$1");
        table.ShowTotalsRow = true;
        table.Field("Value").TotalsRowFormulaA1 = "[1]Sheet1!$A$2";
        table.ShowTotalsRow = false;
        using var target = Load(BookB);

        var copy = source.Worksheet(1).CopyTo(target, "Copy");

        Assert.AreEqual("[2]Sheet1!A1:A3", copy.Cell("A2").FormulaA1);
        Assert.AreEqual(3, copy.Cell("A3").Value);
        Assert.AreEqual("[2]Sheet1!A1:A2", copy.Cell("B1").FormulaA1);
        Assert.AreEqual(2, copy.Cell("B2").Value);
        Assert.AreEqual("[2]Sheet1!$A$1", copy.DefinedName("Extern").RefersTo);
        Assert.AreEqual("C1>[2]Sheet1!$A$1", copy.ConditionalFormats.Single().Values[1].Value);
        var validation = copy.DataValidations.Single();
        Assert.AreEqual("[2]Sheet1!$A$1", validation.MinValue);
        Assert.AreEqual("=[2]Sheet1!$A$3", validation.MaxValue);
        Assert.AreEqual("[2]Sheet1!$A$1", copy.Cell("G2").FormulaA1);
        var copiedTable = copy.Tables.Single();
        copiedTable.ShowTotalsRow = true;
        Assert.AreEqual("[2]Sheet1!$A$2", copiedTable.Field("Value").TotalsRowFormulaA1);
        using var stream = new MemoryStream();
        target.SaveAs(stream, validate: true);
        StringAssert.Contains("f>[2]Sheet1!A1:C1<", ReadSheet(stream));
        StringAssert.Contains("calculatedColumnFormula>[2]Sheet1!$A$1<", ReadTable(stream));
    }

    [Test]
    public void Copy_of_a_range_changes_the_number_in_an_array_formula()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Range("A1:A3").FormulaArrayA1 = "[1]Sheet1!A1:A3";
        using var target = Load(BookB);

        source.Worksheet(1).Range("A1:A3").CopyTo(target.Worksheet(1).Cell("A1"));

        Assert.AreEqual("[2]Sheet1!A1:A3", target.Worksheet(1).Cell("A2").FormulaA1);
        Assert.AreEqual(2, target.Worksheet(1).Cell("A2").Value);
    }

    [Test]
    public void Copy_of_a_cell_changes_the_number_in_an_array_formula()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Range("A1:A1").FormulaArrayA1 = "SUM([1]Sheet1!A1:A3*2)";
        using var target = Load(BookB);
        var cell = target.Worksheet(1).Cell("A1");

        cell.CopyFrom(source.Worksheet(1).Cell("A1"));

        Assert.True(cell.HasArrayFormula);
        Assert.AreEqual("SUM([2]Sheet1!A1:A3*2)", cell.FormulaA1);
        Assert.AreEqual(13, cell.Value);
    }

    [Test]
    public void Copy_of_a_link_without_sheets_is_valid()
    {
        using var source = Load(new Link("a.xlsx", """
            <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
                <definedNames><definedName name="Error" refersTo="=#N/A"/></definedNames>
              </externalBook>
            </externalLink>
            """));
        source.Worksheet(1).Cell("A1").FormulaA1 = "ISNA([1]!Error)";
        using var target = new XLWorkbook();
        source.Worksheet(1).CopyTo(target);

        using var loaded = Reload(target);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(true, loaded.Worksheet(1).Cell("A1").Value);
    }

    // The path of a link is relative to the folder of its workbook. The first folder has the source.
    [TestCase("Jan", "data 1#.xlsx", "data 1#.xlsx", "[1]", "data 1#.xlsx")]
    [TestCase("Jan", "other.xlsx", "data.xlsx", "[2]", "other.xlsx;data.xlsx")]
    [TestCase("Feb", "data.xlsx", "data.xlsx", "[2]", "data.xlsx;*/Jan/data.xlsx")]
    [TestCase("Feb", "../jan/data 1#.xlsx", "data 1#.xlsx", "[1]", "../jan/data 1#.xlsx")]
    [TestCase("Feb", "data.xlsx", "../50%2.xlsx", "[2]", "data.xlsx;../50%2.xlsx")]
    [TestCase(null, "data.xlsx", "../50%2.xlsx", "[2]", "data.xlsx;*/50%2.xlsx")]
    [TestCase(null, "data.xlsx", "data.xlsx", "[2]", "data.xlsx;*/Jan/data.xlsx")]
    public void Copy_keeps_the_file_of_a_relative_path(string targetFolder, string targetPath, string sourcePath, string number, string paths)
    {
        var root = Directory.CreateTempSubdirectory("closed xml#");
        try
        {
            using var source = new XLWorkbook(CreateFileInFolder("Jan", sourcePath));
            using var target = targetFolder is null ? Load(GetLink(targetPath)) : new XLWorkbook(CreateFileInFolder(targetFolder, targetPath));
            source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!A1";

            target.Worksheet(1).Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));

            Assert.AreEqual(number + "Sheet1!A1", target.Worksheet(1).Cell("A1").FormulaA1);
            using var stream = new MemoryStream();
            target.SaveAs(stream, validate: true);
            var expected = paths.Split(';').Select(path => path.StartsWith('*') ? new Uri(root.FullName + path[1..]).AbsoluteUri : Escape(path));
            CollectionAssert.AreEqual(expected, GetPaths(stream));
        }
        finally
        {
            root.Delete(true);
        }

        string CreateFileInFolder(string folder, string path)
        {
            var file = Path.Combine(root.CreateSubdirectory(folder).FullName, Guid.NewGuid() + ".xlsx");
            using var stream = CreateFile(GetLink(path));
            File.WriteAllBytes(file, stream.ToArray());
            return file;
        }

        static Link GetLink(string path) => BookA with { Path = Escape(path) };

        static string Escape(string path) => string.Join('/', path.Split('/').Select(Uri.EscapeDataString));
    }

    [Test]
    public void Copy_after_a_save_to_a_different_folder_uses_the_new_folder()
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            var sourcePath = Path.Combine(root.CreateSubdirectory("Jan").FullName, "source.xlsx");
            using (var stream = CreateFile(BookA))
                File.WriteAllBytes(sourcePath, stream.ToArray());

            using var source = new XLWorkbook(sourcePath);
            source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1";
            using var target = new XLWorkbook();
            target.AddWorksheet().Cell("B1").Value = 1;
            target.SaveAs(Path.Combine(root.FullName, "Jan", "target.xlsx"));
            target.Worksheet(1).Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));
            target.SaveAs(Path.Combine(root.CreateSubdirectory("Feb").FullName, "target.xlsx"));

            target.Worksheet(1).Cell("A2").CopyFrom(source.Worksheet(1).Cell("A1"));

            Assert.AreEqual("[1]Sheet1!$A$1", target.Worksheet(1).Cell("A1").FormulaA1);
            Assert.AreEqual("[2]Sheet1!$A$1", target.Worksheet(1).Cell("A2").FormulaA1);
        }
        finally
        {
            root.Delete(true);
        }
    }

    [TestCase("https://example.com/a.xlsx", PathType)]
    [TestCase("a.xlsx", "http://schemas.microsoft.com/office/2006/relationships/xlExternalLinkPath/xlStartup")]
    [TestCase("a%00.xlsx", PathType)]
    public void Path_that_is_not_relative_to_the_workbook_stays(string path, string type)
    {
        var file = new XLExternalFile(new Uri(path, UriKind.RelativeOrAbsolute), type);

        Assert.AreSame(file, file.GetAbsolute(Path.Combine(Path.GetTempPath(), "b.xlsx")));
    }

    [Test]
    public void Files_are_equal_with_the_same_type_and_path()
    {
        var file = new XLExternalFile(new Uri("a.xlsx", UriKind.Relative), PathType);

        Assert.AreEqual(file, new XLExternalFile(new Uri("A.xlsx", UriKind.Relative), PathType));
        Assert.AreEqual(file.GetHashCode(), new XLExternalFile(new Uri("A.xlsx", UriKind.Relative), PathType).GetHashCode());
        Assert.AreNotEqual(file, file with { RelationshipType = PathType + "/xlStartup" });
        Assert.AreNotEqual(file, new XLExternalFile(new Uri("b.xlsx", UriKind.Relative), PathType));
        Assert.False(file.Equals(null));
    }

    [Test]
    public void Copy_keeps_the_file_of_a_link_that_is_not_readable()
    {
        // The second sheet has the name of the first one.
        var link = new Link("a.xlsx", BookA.Content.Replace("My Sheet", "Sheet1"));
        using var source = Load(link);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1";
        using var target = Load(BookB, link);
        var ws = target.Worksheet(1);

        ws.Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));

        Assert.AreEqual("[3]Sheet1!$A$1", ws.Cell("A1").FormulaA1);
        Assert.Throws<NotImplementedException>(() => _ = ws.Cell("A1").Value);
        using var stream = new MemoryStream();
        target.SaveAs(stream);
        CollectionAssert.AreEqual(new[] { "b.xlsx", "a.xlsx", "a.xlsx" }, GetPaths(stream));

        using var readable = Load(BookA);
        readable.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1";
        ws.Cell("A2").CopyFrom(readable.Worksheet(1).Cell("A1"));
        Assert.AreEqual("[3]Sheet1!$A$1", ws.Cell("A2").FormulaA1);
        Assert.AreEqual(1.5, ws.Cell("A1").Value);
    }

    [Test]
    public void Copy_that_throws_adds_no_link()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Range("A1:A2").FormulaArrayA1 = "[1]Sheet1!A1:A2";
        source.Worksheet(1).Range("B1:B2").FormulaArrayA1 = "[1]Sheet1!A1:A2";
        using var target = new XLWorkbook();
        var ws = target.AddWorksheet();
        ws.Cell("B1").InsertTable(new[] { 1, 2 });

        Assert.Throws<InvalidOperationException>(() => ws.Cell("A1").CopyFrom(source.Worksheet(1).Range("A1:B2")));

        Assert.IsEmpty(target.ExternalBooks);
    }

    [Test]
    public void Copy_adds_the_missing_values_to_a_link_for_the_same_file()
    {
        // The target has a different value for A1 and other sheets. Its file also has a second path of the workbook.
        var link = new Link("A.xlsx", """
            <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xxl21" xmlns:xxl21="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021">
              <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
                <xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>
                <sheetNames><sheetName val="First"/><sheetName val="Sheet1"/></sheetNames>
                <definedNames><definedName name="Rate" refersTo="=Sheet1!$A$1" sheetId="1"/></definedNames>
                <sheetDataSet><sheetData sheetId="1"><row r="1"><cell r="A1"><v>7</v></cell></row></sheetData></sheetDataSet>
              </externalBook>
            </externalLink>
            """);
        using var source = Load(BookA);
        source.Worksheet(1).Cell("B1").FormulaA1 = "SUM([1]Sheet1!$A$1:$A$3)+'[1]My Sheet'!$A$1+[1]!Rate";
        using var stream = new MemoryStream();
        using (var target = Load(link))
        {
            var ws = target.Worksheet(1);
            ws.Cell("A1").FormulaA1 = "[1]Sheet1!A1+[1]Sheet1!Rate";
            ws.Cell("B1").CopyFrom(source.Worksheet(1).Cell("B1"));

            Assert.AreEqual("SUM([1]Sheet1!$A$1:$A$3)+'[1]My Sheet'!$A$1+[1]!Rate", ws.Cell("B1").FormulaA1);
            Assert.AreEqual(32, ws.Cell("B1").Value);
            Assert.AreEqual(14, ws.Cell("A1").Value);
            target.SaveAs(stream, validate: true);
        }

        CollectionAssert.AreEqual(new[] { "A.xlsx" }, GetPaths(stream));
        using (var document = SpreadsheetDocument.Open(stream, false))
        {
            var root = XElement.Load(document.WorkbookPart.ExternalWorkbookParts.Single().GetStream());
            CollectionAssert.AreEqual(new[] { "alternateUrls", "sheetNames", "definedNames", "sheetDataSet" }, root.Elements().Single().Elements().Select(x => x.Name.LocalName));
            CollectionAssert.AreEqual(new[] { "First", "Sheet1", "My Sheet", "Unread" }, root.Descendants(Main + "sheetName").Select(x => x.Attribute("val")?.Value));
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(32, loaded.Worksheet(1).Cell("B1").Value);
        Assert.AreEqual(14, loaded.Worksheet(1).Cell("A1").Value);
    }

    // The target calculated its formulas with the values of its file. The copy adds a value for A5.
    [TestCase("[1]Sheet1!A5", "0", "7")]
    [TestCase("SUM([1]Sheet1!A1:A9)+1", "1", "8")]
    [TestCase("SUM(Extern)+1", "1", "8")]
    [TestCase("[1]!Late+1", "1", "8")]
    public void New_values_of_a_link_make_its_formulas_dirty(string formula, string oldValue, string newValue)
    {
        using var source = Load(new Link("a.xlsx", GetBook("""<definedName name="Late" refersTo="=Sheet1!$A$5"/>""", """<sheetData sheetId="0"><row r="5"><cell r="A5"><v>7</v></cell></row></sheetData>""")));
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$5";
        using var original = Load(new Link("a.xlsx", GetBook("""<definedName name="Late" refersTo="=Sheet1!$A$5"/>""", """<sheetData sheetId="0"/>""")));
        original.DefinedNames.Add("Extern", "[1]Sheet1!$A$1:$A$9");
        original.Worksheet(1).Cell("B1").FormulaA1 = formula;
        original.Worksheet(1).Cell("C1").FormulaA1 = "B1&\"\"";
        original.Worksheet(1).Cell("D1").FormulaA1 = "1+1";
        using var stream = new MemoryStream();
        original.SaveAs(stream, new ClosedXML.Excel.SaveOptions { EvaluateFormulasBeforeSaving = true });
        using var loaded = new XLWorkbook(stream);
        foreach (var target in new[] { original, loaded })
        {
            var ws = target.Worksheet(1);
            Assert.AreEqual(oldValue, ws.Cell("C1").Value.ToString());

            ws.Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));

            Assert.True(ws.Cell("C1").NeedsRecalculation);
            Assert.False(ws.Cell("D1").NeedsRecalculation);
            Assert.AreEqual(newValue, ws.Cell("C1").Value.ToString());
        }
    }

    // ClosedXML can't calculate a formula with a DDE link, but it can use its result from the file. The copy adds a link, or it
    // adds values to the second link.
    [Test]
    public void Copy_keeps_the_results_of_formulas_with_other_links([Values] bool hasLink, [Values] bool hasDependencies)
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$2";
        using var stream = CreateFile(hasLink ? [Dde, new Link("a.xlsx", GetBook("", """<sheetData sheetId="0"/>"""))] : [Dde]);
        using (var document = SpreadsheetDocument.Open(stream, true))
        {
            var cell = new Cell { CellReference = "A1", CellFormula = new CellFormula("[1]!Item"), CellValue = new CellValue("5") };
            document.WorkbookPart!.WorksheetParts.Single().Worksheet!.GetFirstChild<SheetData>()!.AppendChild(new Row(cell) { RowIndex = 1 });
        }

        using var target = new XLWorkbook(stream);
        var ws = target.Worksheet(1);
        if (hasDependencies)
        {
            ws.Cell("C1").FormulaA1 = "1+1";
            Assert.AreEqual(2, ws.Cell("C1").Value);
        }

        ws.Cell("B1").CopyFrom(source.Worksheet(1).Cell("A1"));

        Assert.AreEqual("[2]Sheet1!$A$2", ws.Cell("B1").FormulaA1);
        Assert.False(ws.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(5, ws.Cell("A1").Value);
        Assert.AreEqual(2, ws.Cell("B1").Value);
    }

    [Test]
    public void Copy_adds_old_values_of_a_sheet_that_excel_could_not_read()
    {
        // The source has old values, because Excel could not read the sheet. The target has a new value for A1.
        using var source = Load(new Link("a.xlsx", GetBook("", """<sheetData sheetId="0" refreshError="1"><row r="1"><cell r="A1"><v>7</v></cell><cell r="B1"/></row><row r="5"><cell r="A5"><v>8</v></cell></row></sheetData>""")));
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1&\"|\"&[1]Sheet1!$A$5&\"|\"&ISBLANK([1]Sheet1!$B$1)";
        using var target = Load(new Link("a.xlsx", GetBook("", """<sheetData sheetId="0"><row r="1"><cell r="A1"><v>1</v></cell></row></sheetData>""")));

        target.Worksheet(1).Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));

        Assert.AreEqual("1|8|TRUE", target.Worksheet(1).Cell("A1").Value);
    }

    [Test]
    public void Unreadable_sheet_gets_no_values_of_a_copy()
    {
        // With the values of the source, the unreadable cell A9 would be blank.
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1";
        using var target = Load(new Link("a.xlsx", GetBook("", """<sheetData sheetId="0"><row r="2"><cell r="A2"><v>5</v></cell></row><row r="9"><cell r="A9"><v>unreadable</v></cell></row></sheetData>""")));
        var ws = target.Worksheet(1);

        ws.Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));

        Assert.AreEqual("[1]Sheet1!$A$1", ws.Cell("A1").FormulaA1);
        Assert.Throws<NotImplementedException>(() => _ = ws.Cell("A1").Value);
        using var stream = new MemoryStream();
        target.SaveAs(stream);
        using var document = SpreadsheetDocument.Open(stream, false);
        var root = XElement.Load(document.WorkbookPart.ExternalWorkbookParts.Single().GetStream());
        CollectionAssert.AreEqual(new[] { "5", "unreadable", "10" }, root.Descendants(Main + "v").Select(x => x.Value));
    }

    [Test]
    public void Copy_adds_the_names_of_a_link()
    {
        // The file can have a name without a reference.
        using var source = Load(new Link("a.xlsx", GetBook("""<definedName name="First" refersTo="=Sheet1!$A$1"/><definedName name="Second"/><definedName name="Third" refersTo="=Sheet1!$A$3"/>""", "")));
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]!First";
        using var target = Load(new Link("a.xlsx", GetBook("""<definedName name="first"/><definedName name="Third" refersTo="=Sheet1!$A$9"/>""", "")));
        target.Worksheet(1).Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));
        using var stream = new MemoryStream();
        target.SaveAs(stream, validate: true);

        using var document = SpreadsheetDocument.Open(stream, false);
        var root = XElement.Load(document.WorkbookPart.ExternalWorkbookParts.Single().GetStream());
        CollectionAssert.AreEqual(
            new[] { "First =Sheet1!$A$1", "Third =Sheet1!$A$9", "Second " },
            root.Descendants(Main + "definedName").Select(x => $"{x.Attribute("name")?.Value} {x.Attribute("refersTo")?.Value}"));
    }

    [Test]
    public void Copy_changes_the_number_in_the_link_of_a_picture()
    {
        using var file = DrawingLinkFile.CreateCameraPicture("[1]Sheet1!$A$1");
        AddLinks(file, BookA);
        using var source = new XLWorkbook(file);
        using var target = Load(BookB);
        source.Worksheet("Form").Pictures.Single().CopyTo(target.Worksheet(1));
        using var stream = new MemoryStream();
        target.SaveAs(stream);

        using var document = SpreadsheetDocument.Open(stream, false);
        StringAssert.Contains("cellRange=\"[2]Sheet1!$A$1\"", DrawingLinkFile.ReadText(document.WorkbookPart!.WorksheetParts.Single().DrawingsPart));
        CollectionAssert.AreEqual(new[] { "b.xlsx", "a.xlsx" }, GetPaths(stream));
    }

    [Test]
    public void Copy_keeps_a_formula_that_the_parser_does_not_know()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").CreateDataValidation().MinValue = "[1]Sheet1!A1+";
        using var target = new XLWorkbook();

        var copy = source.Worksheet(1).CopyTo(target);

        Assert.AreEqual("[1]Sheet1!A1+", copy.DataValidations.Single().MinValue);
    }

    [Test]
    public void Changed_link_keeps_the_unreadable_values_of_a_sheet()
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$2";
        var link = new Link("a.xlsx", """
            <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
                <sheetNames><sheetName val="Broken"/><sheetName val="Sheet1"/></sheetNames>
                <sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>unreadable</v></cell></row></sheetData></sheetDataSet>
              </externalBook>
            </externalLink>
            """);
        using var target = Load(link);
        target.Worksheet(1).Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));
        using var stream = new MemoryStream();
        target.SaveAs(stream);

        using var document = SpreadsheetDocument.Open(stream, false);
        var root = XElement.Load(document.WorkbookPart.ExternalWorkbookParts.Single().GetStream());
        CollectionAssert.AreEqual(new[] { "unreadable", "1.5", "x_x0001_", "2", "1", "0", "3", "#N/A", "10" }, root.Descendants(Main + "v").Select(x => x.Value));
        CollectionAssert.AreEqual(new[] { "0", "1", "2" }, root.Descendants(Main + "sheetData").Select(x => x.Attribute("sheetId")?.Value));
    }

    [Test]
    public void Later_copy_adds_values_that_the_source_got_after_the_first_copy()
    {
        using var other = Load(BookA);
        other.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$2";
        using var source = Load(new Link("a.xlsx", GetBook("", """<sheetData sheetId="0"><row r="1"><cell r="A1"><v>1</v></cell></row></sheetData>""")));
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1";
        using var target = new XLWorkbook();
        var ws = target.AddWorksheet();
        ws.Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));

        source.Worksheet(1).Cell("A2").CopyFrom(other.Worksheet(1).Cell("A1"));
        ws.Cell("A2").CopyFrom(source.Worksheet(1).Cell("A2"));

        Assert.AreEqual(1, ws.Cell("A1").Value);
        Assert.AreEqual(2, ws.Cell("A2").Value);
    }

    // The target has the values 7 and 8 of A1 and A9. The source has the value 1.5 of A1.
    [TestCase(false, "1.5|8|2")]
    [TestCase(true, "1.5|8|2")]
    public void Copy_replaces_old_values_of_a_sheet_that_excel_could_not_read(bool isSaved, string expected)
    {
        using var source = Load(BookA);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$A$1&\"|\"&[1]Sheet1!$A$9&\"|\"&[1]Sheet1!$A$2";
        var link = new Link("a.xlsx", GetBook("", """<sheetData sheetId="0" refreshError="1"><row r="1"><cell r="A1"><v>7</v></cell></row><row r="9"><cell r="A9"><v>8</v></cell></row></sheetData>"""));
        var target = Load(link);
        target.Worksheet(1).Cell("A1").CopyFrom(source.Worksheet(1).Cell("A1"));
        if (isSaved)
            target = Reload(target);

        target.RecalculateAllFormulas();
        Assert.AreEqual(expected, target.Worksheet(1).Cell("A1").Value);
    }

    [Test]
    public void Copy_keeps_the_state_of_sheets_without_values()
    {
        // Excel could not read the first sheet, and the second one has a value that is not a number.
        var link = new Link("a.xlsx", GetBook("", """
            <sheetData sheetId="0" refreshError="1"><row r="2"><cell r="B2"><v>5</v></cell><cell r="C2"/></row></sheetData>
            <sheetData sheetId="1"><row r="1"><cell r="A1"><v>1</v></cell><cell r="B1"><v>x</v></cell></row></sheetData>
            """));
        using var source = Load(link);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]Sheet1!$B$2&\"|\"&ISBLANK([1]Sheet1!$C$2)&\"|\"&ISREF([1]Sheet1!$A$1)";
        source.Worksheet(1).Cell("A2").FormulaA1 = "'[1]My Sheet'!$A$1";
        using var target = new XLWorkbook();
        source.Worksheet(1).CopyTo(target);

        using var loaded = Reload(target);
        var failed = new List<IXLCell>();
        loaded.RecalculateAllFormulas(failed);
        Assert.AreEqual("5|TRUE|FALSE", loaded.Worksheet(1).Cell("A1").Value);
        Assert.AreEqual("A2", failed.Single().Address.ToString());

        // A sheet without readable values gets the values of a different copy.
        using var other = Load(BookA);
        other.Worksheet(1).Cell("A2").FormulaA1 = "'[1]My Sheet'!$A$1";
        loaded.Worksheet(1).Cell("A2").CopyFrom(other.Worksheet(1).Cell("A2"));
        Assert.AreEqual(10, loaded.Worksheet(1).Cell("A2").Value);
    }

    [Test]
    [Issue("423")]
    public void Copy_keeps_the_link_to_data_of_a_different_program()
    {
        using var source = Load(Dde, BookA, Ole);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[2]Sheet1!A1";
        source.Worksheet(1).Cell("A2").FormulaA1 = "[1]!Item";
        source.Worksheet(1).Cell("A3").FormulaA1 = "[3]!Item+[1]!Item";
        using var stream = new MemoryStream();
        using (var target = new XLWorkbook())
        {
            source.Worksheet(1).CopyTo(target);
            source.Worksheet(1).CopyTo(target, "Second");
            foreach (var sheet in target.Worksheets)
            {
                Assert.AreEqual("[1]Sheet1!A1", sheet.Cell("A1").FormulaA1);
                Assert.AreEqual("[2]!Item", sheet.Cell("A2").FormulaA1);
                Assert.AreEqual("[3]!Item+[2]!Item", sheet.Cell("A3").FormulaA1);
            }

            target.SaveAs(stream);

            // The next save has the links in its source.
            target.Save();

            // The validation writes the links in a different form, so it has its own file.
            using var validated = new MemoryStream();
            target.SaveAs(validated, validate: true);
        }

        CollectionAssert.AreEqual(new[] { "a.xlsx", "", "data.docx" }, GetFiles(stream));
        CollectionAssert.AreEqual(new[] { XmlStart + Dde.Content, XmlStart + Ole.Content }, ReadLinks(stream).Skip(1));

        // The links of the file are equal to the links of the source.
        using var loaded = new XLWorkbook(stream);
        loaded.Worksheet(1).Cell("B1").CopyFrom(source.Worksheet(1).Cell("A3"));
        Assert.AreEqual("[3]!Item+[2]!Item", loaded.Worksheet(1).Cell("B1").FormulaA1);
    }

    [TestCase("[1]!'EURUSD,BID'", "[2]!'EURUSD,BID'")]
    [TestCase("[1]!'It''s a/b'+$A$1", "[2]!'It''s a/b'+$A$1")]
    [TestCase("[1]!''''&\"'\"", "[2]!''''&\"'\"")]
    [Issue("423")]
    public void Copy_changes_the_number_before_an_item_in_quotes(string formula, string expected)
    {
        using var source = Load(Dde);
        var ws = source.Worksheet(1);
        ws.Cell("C1").FormulaA1 = formula;
        ws.Range("C2:C3").FormulaArrayA1 = formula;
        ws.Range("C1:C3").AddConditionalFormat().WhenIsTrue("=" + formula).Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("C1:C3").CreateDataValidation().Custom(formula);
        using var target = Load(BookB);

        ws.CopyTo(target, "Copy");
        target.Worksheet(1).Cell("C1").CopyFrom(ws.Cell("C1"));

        var copy = target.Worksheet("Copy");
        Assert.AreEqual(expected, target.Worksheet(1).Cell("C1").FormulaA1);
        Assert.AreEqual(expected, copy.Cell("C1").FormulaA1);
        Assert.AreEqual(expected, copy.Cell("C2").FormulaA1);
        Assert.AreEqual(expected, copy.ConditionalFormats.Single().Values[1].Value);
        Assert.AreEqual(expected, copy.DataValidations.Single().MinValue);
    }

    [Test]
    [Issue("423")]
    public void Insert_of_a_row_changes_a_formula_with_an_item_in_quotes()
    {
        using var wb = Load(Dde);
        var ws = wb.Worksheet(1);
        ws.Cell("C1").FormulaA1 = "[1]!'EURUSD,BID'*A5";

        ws.Row(3).InsertRowsAbove(1);

        Assert.AreEqual("[1]!'EURUSD,BID'*A6", ws.Cell("C1").FormulaA1);
    }

    [Test]
    [Issue("423")]
    public void Copy_does_not_use_a_different_link_to_the_same_program()
    {
        using var source = Load(Dde);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]!Item";
        using var target = Load(new Link(null, Dde.Content.Replace("\"b\"", "\"c\"")), Ole);

        source.Worksheet(1).CopyTo(target, "Copy");

        Assert.AreEqual("[3]!Item", target.Worksheet("Copy").Cell("A1").FormulaA1);
    }

    [Test]
    [Issue("423")]
    public void Path_of_a_copied_link_to_a_different_program_is_absolute_in_a_different_folder()
    {
        using var file = new TemporaryFile();
        File.WriteAllBytes(file.Path, CreateFile(Ole).ToArray());
        using var source = new XLWorkbook(file.Path);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]!Item";
        using var target = new XLWorkbook();
        using var stream = new MemoryStream();

        source.Worksheet(1).CopyTo(target);
        target.SaveAs(stream, validate: true);

        CollectionAssert.AreEqual(new[] { new Uri(Path.Combine(Path.GetDirectoryName(file.Path)!, "data.docx")).AbsoluteUri }, GetFiles(stream));
    }

    // The workbooks have the same relative path, but it is a different file for each folder.
    [TestCase("Jan", "data.docx", "Feb", "data.docx", 2)]
    [TestCase("Jan", "data.docx", "Feb", "../Jan/data.docx", 1)]
    [TestCase("Jan", "data.docx", "Jan", "data.docx", 1)]
    [TestCase("Jan", "../data.docx", "Feb", "../data.docx", 1)]
    [Issue("423")]
    public void Copy_uses_the_link_of_the_target_only_for_the_same_file(string sourceFolder, string sourcePath, string targetFolder, string targetPath, int expectedNumber)
    {
        var root = Directory.CreateTempSubdirectory();
        try
        {
            using var source = Open(sourceFolder, "source.xlsx", sourcePath);
            source.Worksheet(1).Cell("A1").FormulaA1 = "[1]!Item";
            using var target = Open(targetFolder, "target.xlsx", targetPath);

            source.Worksheet(1).CopyTo(target, "Copy");

            Assert.AreEqual($"[{expectedNumber}]!Item", target.Worksheet("Copy").Cell("A1").FormulaA1);
        }
        finally
        {
            root.Delete(true);
        }

        XLWorkbook Open(string folder, string fileName, string path)
        {
            var file = Path.Combine(root.CreateSubdirectory(folder).FullName, fileName);
            File.WriteAllBytes(file, CreateFile(Ole with { Path = path }).ToArray());
            return new XLWorkbook(file);
        }
    }

    [Test]
    [Issue("423")]
    public void Second_copy_after_a_save_uses_the_link_of_the_first_copy()
    {
        using var sourceFile = new TemporaryFile();
        using var targetFile = new TemporaryFile();
        File.WriteAllBytes(sourceFile.Path, CreateFile(Ole).ToArray());
        using var source = new XLWorkbook(sourceFile.Path);
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]!Item";
        using var target = new XLWorkbook();
        source.Worksheet(1).CopyTo(target);
        target.SaveAs(targetFile.Path);

        source.Worksheet(1).CopyTo(target, "Second");

        Assert.AreEqual("[1]!Item", target.Worksheet("Second").Cell("A1").FormulaA1);
    }

    [Test]
    public void Link_that_is_not_readable_keeps_its_number()
    {
        using var source = Load(new Link(null, "<other/>"));
        source.Worksheet(1).Cell("A1").FormulaA1 = "[1]!Item";
        using var target = new XLWorkbook();

        source.Worksheet(1).CopyTo(target);

        Assert.AreEqual("[1]!Item", target.Worksheet(1).Cell("A1").FormulaA1);
        using var stream = new MemoryStream();
        target.SaveAs(stream);
        Assert.IsEmpty(GetPaths(stream));
    }

    // A workbook from a template is a new file, so the save writes all links.
    [TestCase(false, "a.xlsx;b.xlsx")]
    [TestCase(true, ";a.xlsx")]
    public void Workbook_from_a_template_keeps_its_links(bool startsWithDdeLink, string expected)
    {
        using var file = new TemporaryFile();
        using (var stream = CreateFile(startsWithDdeLink ? [Dde, BookA] : [BookA, BookB]))
            File.WriteAllBytes(file.Path, stream.ToArray());

        using var wb = XLWorkbook.OpenFromTemplate(file.Path);
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true);

        Assert.AreEqual(expected, string.Join(";", GetFiles(saved).Select(static x => x.Split(' ')[0])));
    }

    private static string GetBook(string names, string sheets)
    {
        return $"""
            <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
                <sheetNames><sheetName val="Sheet1"/><sheetName val="My Sheet"/><sheetName val="Unread"/></sheetNames>
                <definedNames>{names}</definedNames>
                <sheetDataSet>{sheets}</sheetDataSet>
              </externalBook>
            </externalLink>
            """;
    }

    private static XLWorkbook Load(params Link[] links) => new(CreateFile(links));

    private static XLWorkbook Reload(XLWorkbook wb)
    {
        var stream = new MemoryStream();
        using (wb)
            wb.SaveAs(stream, validate: true);

        return new XLWorkbook(stream);
    }

    private static MemoryStream CreateFile(params Link[] links)
    {
        var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet();
            wb.SaveAs(stream);
        }

        AddLinks(stream, links);
        return stream;
    }

    private static void AddLinks(MemoryStream stream, params Link[] links)
    {
        using var document = SpreadsheetDocument.Open(stream, true);
        var workbookPart = document.WorkbookPart!;
        var references = new ExternalReferences();
        foreach (var link in links)
        {
            var part = workbookPart.AddNewPart<ExternalWorkbookPart>();
            using var content = new MemoryStream(Encoding.UTF8.GetBytes(link.Content));
            part.FeedData(content);
            if (link.RelationshipType is not null)
            {
                part.AddExternalRelationship(link.RelationshipType, new Uri(link.Path, UriKind.Relative), "rId1");
            }
            else if (link.Path is not null)
            {
                part.AddExternalRelationship(PathType, new Uri(link.Path, UriKind.Relative), "rId1");
                part.AddExternalRelationship(PathType, new Uri("https://example.com/a.xlsx"), "rId2");
            }

            references.AppendChild(new ExternalReference { Id = workbookPart.GetIdOfPart(part) });
        }

        workbookPart.Workbook!.InsertAfter(references, workbookPart.Workbook.Sheets);
    }

    /// <summary>
    /// Get the paths of the different workbooks in the order of their numbers.
    /// </summary>
    private static List<string> GetPaths(Stream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        var workbookPart = document.WorkbookPart!;
        return workbookPart.Workbook!.Descendants<ExternalReference>()
            .Select(x => workbookPart.GetPartById(x.Id!.Value!))
            .Select(part => part.ExternalRelationships.Single(x => x.Id == part.RootElement!.GetFirstChild<ExternalBook>()!.Id).Uri.OriginalString)
            .ToList();
    }

    /// <summary>
    /// Get the files of all links in the order of their numbers. A link can have no file or more than one file.
    /// </summary>
    private static List<string> GetFiles(Stream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return GetLinkParts(document).Select(part => string.Join(' ', part.ExternalRelationships.Select(x => x.Uri.OriginalString))).ToList();
    }

    private static List<string> ReadLinks(Stream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return GetLinkParts(document).Select(static part =>
        {
            using var reader = new StreamReader(part.GetStream());
            return reader.ReadToEnd();
        }).ToList();
    }

    private static IEnumerable<OpenXmlPart> GetLinkParts(SpreadsheetDocument document)
    {
        var workbookPart = document.WorkbookPart!;
        return workbookPart.Workbook!.Descendants<ExternalReference>().Select(x => workbookPart.GetPartById(x.Id!.Value!));
    }

    private static string ReadSheet(Stream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return document.WorkbookPart!.WorksheetParts.Last().Worksheet!.OuterXml;
    }

    private static string ReadTable(Stream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        using var reader = new StreamReader(document.WorkbookPart!.WorksheetParts.SelectMany(x => x.TableDefinitionParts).Single().GetStream());
        return reader.ReadToEnd();
    }

    private sealed record Link(string Path, string Content, string RelationshipType = null);
}
