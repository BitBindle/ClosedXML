using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Loading;

/// <summary>
/// Tests for files that Excel writes with an unusual content, or that Excel opens after a repair. The recorded results of Excel
/// from DnaCalc (https://github.com/DnaCalc/DnaCalc, reader_tolerance) are the source of the expected values.
/// </summary>
[TestFixture]
[Issue("369")]
public class FileRepairTests
{
    private const string WorkbookPart = "xl/workbook.xml";
    private const string SheetPart = "xl/worksheets/sheet1.xml";

    [TestCase("<x:f ca=\"1\" />", 7)]
    [TestCase("", 7)]
    [TestCase("<x:f>1+1</x:f>", 4)]
    [TestCase("<x:f t=\"shared\" ref=\"A2:A2\" si=\"0\">1+1</x:f>", 4)]
    public void Cell_of_an_array_has_the_formula_of_the_array(string formula, int valueAfterLoad)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("B1").InsertData(new[] { 1, 2, 3 });
            ws.Range("A1:A3").FormulaArrayA1 = "B1:B3*2";
        });
        // The second cell has a value that is not the result of the array.
        PackageEditor.Edit(file, SheetPart, xml => ReplaceCell(xml, "A2", $"<x:c r=\"A2\">{formula}<x:v>7</x:v></x:c>"));

        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual(7, ws.Cell("A2").CachedValue);

        // Excel calculates the array if it removes a formula in the array.
        Assert.AreEqual(valueAfterLoad, ws.Cell("A2").Value);
        wb.RecalculateAllFormulas();

        Assert.AreEqual(new XLCellValue[] { 2, 4, 6 }, ws.Range("A1:A3").Cells().Select(cell => cell.Value).ToArray());
        Assert.AreEqual("A1:A3", ws.Cell("A2").FormulaReference.ToString());

        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(new[] { "<f t=\"array\" ref=\"A1:A3\">B1:B3*2</f>" }, PackageEditor.ReadElements(saved, SheetPart, "f"));
    }

    [Test]
    public void Group_of_shared_formulas_can_have_a_cell_in_an_array([Values("A2", "C1")] string first)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("B1").InsertData(new[] { 1, 2, 3 });
            ws.Range("A1:A3").FormulaArrayA1 = "B1:B3*2";
            ws.Cell("C1").Value = 0;
            ws.Cell("C3").Value = 0;
        });
        PackageEditor.Edit(file, SheetPart, xml =>
        {
            xml = ReplaceCell(xml, "C1", $"<x:c r=\"C1\">{GetFormula("C1")}</x:c>");
            xml = ReplaceCell(xml, "A2", $"<x:c r=\"A2\">{GetFormula("A2")}<x:v>7</x:v></x:c>");
            return ReplaceCell(xml, "C3", $"<x:c r=\"C3\">{GetFormula("C3")}</x:c>");
        });

        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual(4, ws.Cell("A2").Value);
        Assert.AreEqual("A1:A3", ws.Cell("A2").FormulaReference.ToString());
        Assert.AreEqual("1+1", ws.Cell("C3").FormulaA1);
        Assert.AreEqual(2, ws.Cell("C3").Value);

        string GetFormula(string address)
        {
            if (address == "C1" && first == "A2")
                return "<x:f>0</x:f>";

            return address == first ? "<x:f t=\"shared\" ref=\"A1:C3\" si=\"0\">1+1</x:f>" : "<x:f t=\"shared\" si=\"0\" />";
        }
    }

    [Test]
    public void Cell_of_a_spill_range_has_no_formula()
    {
        using var file = CreateFile(ws => ws.Cell("A1").SetDynamicFormulaA1("SEQUENCE(2)"));
        PackageEditor.Edit(file, SheetPart, xml => ReplaceCell(xml, "A2", "<x:c r=\"A2\"><x:f ca=\"1\" /><x:v>2</x:v></x:c>"));

        using var wb = new XLWorkbook(file);
        wb.RecalculateAllFormulas();

        var ws = wb.Worksheet("S1");
        Assert.AreEqual(1, ws.Cell("A1").Value);
        Assert.AreEqual(2, ws.Cell("A2").Value);
        Assert.False(ws.Cell("A2").HasFormula);
    }

    [Test]
    public void Cell_with_an_empty_formula_keeps_its_value()
    {
        using var file = CreateFile(ws => ws.Cell("A1").Value = 5);
        PackageEditor.Edit(file, SheetPart, xml => ReplaceCell(xml, "A1", "<x:c r=\"A1\"><x:f /><x:v>5</x:v></x:c>"));

        using var wb = new XLWorkbook(file);
        wb.RecalculateAllFormulas();

        Assert.AreEqual(5, wb.Worksheet("S1").Cell("A1").Value);
        Assert.False(wb.Worksheet("S1").Cell("A1").HasFormula);
    }

    [TestCase(new[] { 1, 1, 5 }, new[] { 1, 6, 5 })]
    [TestCase(new[] { 1, 1, 1 }, new[] { 1, 2, 3 })]
    [TestCase(new[] { 1, 109, 109 }, new[] { 1, 109, 110 })]
    [TestCase(new[] { 2, 2, 3, 3 }, new[] { 2, 4, 3, 5 })]
    [TestCase(new[] { 65534, 65534, 1, 1 }, new[] { 65534, 2, 1, 3 })]
    [TestCase(new[] { 65533, 1, 1, 1 }, new[] { 65533, 1, 65534, 2 })]
    public void Sheet_with_the_id_of_an_earlier_sheet_gets_a_new_id(int[] ids, int[] expected)
    {
        using var file = CreateFileWithSheets(ids);
        using var wb = new XLWorkbook(file);

        for (var save = 1; save <= 2; save++)
        {
            using var saved = PackageEditor.Save(wb);

            Assert.AreEqual(expected, ReadSheets(saved).Select(sheet => (int)sheet.SheetId.Value));
            using var loaded = new XLWorkbook(saved);
            Assert.AreEqual(ids.Select((_, i) => $"S{i + 1}"), loaded.Worksheets.Select(ws => ws.Name));
            Assert.AreEqual(ids.Select((_, i) => $"Text {i + 1}"), loaded.Worksheets.Select(ws => ws.Cell("A1").GetText()));
        }
    }

    [Test]
    public void Delete_of_a_sheet_keeps_the_other_sheet_with_the_same_id([Values("S1", "S2", "S3")] string name)
    {
        using var file = CreateFileWithSheets([1, 1, 5]);
        using var wb = new XLWorkbook(file);
        wb.Worksheet(name).Delete();
        wb.AddWorksheet("New");

        using var saved = PackageEditor.Save(wb);

        Assert.AreEqual(3, ReadSheets(saved).Select(sheet => sheet.SheetId.Value).Distinct().Count());
        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual(new[] { "S1", "S2", "S3", "New" }.Where(n => n != name), loaded.Worksheets.Select(ws => ws.Name));
        Assert.True(loaded.Worksheets.Where(ws => ws.Name != "New").All(ws => ws.Cell("A1").GetText() == "Text " + ws.Name[1..]));
    }

    [Test]
    public void Sheet_with_an_unknown_relationship_is_empty()
    {
        using var file = CreateFileWithSheets([1, 2]);
        PackageEditor.Edit(file, WorkbookPart, xml => xml.Replace($"r:id=\"{ReadSheets(file)[1].Id.Value}\"", "state=\"hidden\" r:id=\"rId99\""));

        using var wb = new XLWorkbook(file);
        Assert.AreEqual("Text 1", wb.Worksheet("S1").Cell("A1").Value);
        Assert.True(wb.Worksheet("S2").IsEmpty());
        Assert.AreEqual(XLWorksheetVisibility.Hidden, wb.Worksheet("S2").Visibility);
        wb.Worksheet("S2").Cell("A1").Value = "new";

        using var saved = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual(new[] { "S1", "S2" }, loaded.Worksheets.Select(ws => ws.Name));
        Assert.AreEqual("new", loaded.Worksheet("S2").Cell("A1").Value);
        Assert.AreEqual(XLWorksheetVisibility.Hidden, loaded.Worksheet("S2").Visibility);
    }

    [Test]
    public void Sheet_in_a_different_file_is_not_repaired()
    {
        using var file = CreateFileWithSheets([1, 2]);
        var oldId = ReadSheets(file)[1].Id.Value;
        file.Position = 0;
        using (var document = SpreadsheetDocument.Open(file, true))
            document.WorkbookPart.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet", new Uri("other.xlsx", UriKind.Relative), "rId99");

        PackageEditor.Edit(file, WorkbookPart, xml => xml.Replace($"r:id=\"{oldId}\"", "r:id=\"rId99\""));

        Assert.Throws<ArgumentOutOfRangeException>(() => _ = new XLWorkbook(file));
    }

    private static MemoryStream CreateFile(Action<IXLWorksheet> fill)
    {
        using var wb = new XLWorkbook();
        fill(wb.AddWorksheet("S1"));
        var file = new MemoryStream();
        wb.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        return file;
    }

    private static MemoryStream CreateFileWithSheets(int[] ids)
    {
        using var wb = new XLWorkbook();
        for (var i = 1; i <= ids.Length; i++)
            wb.AddWorksheet($"S{i}").Cell("A1").Value = $"Text {i}";

        var file = PackageEditor.Save(wb);
        return PackageEditor.Edit(file, WorkbookPart, xml => ids
            .Select((id, i) => (Name: $"name=\"S{i + 1}\"", Old: i + 1, New: id))
            .Aggregate(xml, (text, sheet) => text.Replace($"{sheet.Name} sheetId=\"{sheet.Old}\"", $"{sheet.Name} sheetId=\"{sheet.New}\"")));
    }

    private static Sheet[] ReadSheets(MemoryStream file)
    {
        file.Position = 0;
        using var document = SpreadsheetDocument.Open(file, false);
        return document.WorkbookPart.Workbook.Sheets.Elements<Sheet>().ToArray();
    }

    private static string ReplaceCell(string xml, string address, string cell)
    {
        var oldCell = new Regex($"<x:c r=\"{address}\"(?:[^>]*/>|.*?</x:c>)");
        Assert.AreEqual(1, oldCell.Count(xml));
        return oldCell.Replace(xml, cell);
    }
}
