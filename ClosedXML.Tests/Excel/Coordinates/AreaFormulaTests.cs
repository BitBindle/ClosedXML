using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Coordinates;

/// <summary>
/// Tests of the formulas of conditional formats and data validations. A relative reference belongs to the first
/// cell of the first area.
/// </summary>
[TestFixture]
[Issue("183")]
public class AreaFormulaTests
{
    [TestCaseSource(nameof(GetShiftCases))]
    public void Formula_keeps_its_meaning_after_a_change_of_the_cells(string areas, string formula, Action<IXLWorksheet> change, string expectedRules)
    {
        using var wb = new XLWorkbook();
        var cfSheet = wb.AddWorksheet("CF");
        AddConditionalFormat(cfSheet, areas, formula);
        change(cfSheet);
        Assert.AreEqual(expectedRules, GetConditionalFormats(cfSheet));

        var dvSheet = wb.AddWorksheet("DV");
        AddDataValidation(dvSheet, areas, formula);
        change(dvSheet);
        Assert.AreEqual(expectedRules, GetDataValidations(dvSheet));
    }

    private static IEnumerable<TestCaseData<string, string, Action<IXLWorksheet>, string>> GetShiftCases()
    {
        // The first cell stays.
        yield return new("A1:A10", "$B1>5", ws => ws.Row(1).InsertRowsAbove(2), "A3:A12 $B3>5");
        yield return new("A1:A10", "$B1>$C$4", ws => ws.Row(3).InsertRowsAbove(2), "A1:A12 $B1>$C$6");
        yield return new("C3:C5", "$D$1>A3", ws => ws.Column(2).InsertColumnsBefore(1), "D3:D5 $E$1>A3");
        yield return new("C3:C5", "$D$1>C3", ws => ws.Column(2).Delete(), "B3:B5 $C$1>B3");

        // The first cell goes away.
        yield return new("A1:A10", "$B1>5", ws => ws.Row(1).Delete(), "A1:A9 $B1>5");
        yield return new("A3:A10", "$B3>B1", ws => ws.Rows(2, 4).Delete(), "A2:A7 $B2>#REF!");
        yield return new("A3:A10", "$B3>B3", ws => ws.Rows(2, 4).Delete(), "A2:A7 $B2>B2");
        yield return new("A1:E1", "A$2>5", ws => ws.Column(1).Delete(), "A1:D1 A$2>5");
        yield return new("A1:A3 C5:C6", "B1>5", ws => ws.Rows(1, 3).Delete(), "C2:C3 D2>5");
        yield return new("A1:A3", "B1>5", ws => ws.Range("A1:A1").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A2 B2>5");

        // A split can put another area first. The formula stays with the area of the old first cell.
        yield return new("A1:C3", "A1>5", ws => ws.Range("A1:A1").InsertRowsAbove(2), "A3:A5 B1:C3 A3>5");
        yield return new("C3:E5", "C3>5", ws => ws.Range("C3:C3").InsertColumnsBefore(2), "E3:G3 C4:E5 E3>5");
        yield return new("A1:C3", "A1>5", ws => ws.Range("B1:B3").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A3 C1:C3 A1>5");
        yield return new("A1:B3", "A1>5", ws => ws.Range("A1:A3").Delete(XLShiftDeletedCells.ShiftCellsUp), "B1:B3 B1>5");

        // An insert or a delete does not move the first cell of full rows and full columns.
        yield return new("A1:A1048576", "B1>5", ws => ws.Row(1).InsertRowsAbove(2), "A1:A1048576 B1>5");
        yield return new("A1:A1048576", "B1>5", ws => ws.Row(1).Delete(), "A1:A1048576 B1>5");
        yield return new("A1:XFD1", "A2>5", ws => ws.Column(1).InsertColumnsBefore(2), "A1:XFD1 A2>5");

        // The last row and the last column.
        yield return new("A1048576 C1:C2", "B1048576>5", ws => ws.Row(5).InsertRowsAbove(1), "C1:C2 D1>5");
        yield return new("XFD1 C5:C6", "$A1>5", ws => ws.Column(5).InsertColumnsBefore(1), "C5:C6 $A5>5");
        yield return new("A1:A3", "B1>5", ws => ws.Rows(1, 3).Delete(), "");
    }

    [TestCase("A1", "A2:A10 $B2>5")]
    [TestCase("A2", "A1:A1 A3:A10 $B1>5")]
    [TestCase("A1:A10", "")]
    public void Clear_moves_the_formula_to_the_first_cell_that_stays(string cleared, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddConditionalFormat(ws, "A1:A10", "$B1>5");
        AddDataValidation(ws, "A1:A10", "$B1>5");

        ws.Range(cleared).Clear();

        Assert.AreEqual(expected, GetConditionalFormats(ws));
        Assert.AreEqual(expected, GetDataValidations(ws));
    }

    [Test]
    public void New_data_validation_moves_the_formula_of_the_split_data_validation()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddDataValidation(ws, "A1:A10", "B1>0");

        AddDataValidation(ws, "A1:A3", "C1>0");

        Assert.AreEqual("A4:A10 B4>0 | A1:A3 C1>0", GetDataValidations(ws));
    }

    [Test]
    public void Change_of_the_ranges_moves_the_formula_of_the_data_validation()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddDataValidation(ws, "A5:A6 C2:C3", "B5>0");
        var validation = ws.DataValidations.Single();

        validation.RemoveRange(ws.Range("A5:A6"));
        Assert.AreEqual("C2:C3 D2>0", GetDataValidations(ws));

        validation.AddRange(ws.Range("C1:C4"));
        Assert.AreEqual("C1:C4 D1>0", GetDataValidations(ws));

        ws.DataValidations.Delete(_ => true);
        ws.Range("C1:C1").CreateDataValidation().List("a");
        ws.DataValidations.Add(validation);
        Assert.AreEqual("C1:C4 D1>0", GetDataValidations(ws));
    }

    [Test]
    public void Formulas_of_other_sheets_change()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        var data = wb.AddWorksheet("Data");
        ws.Cell("A1").CreateDataValidation().List(data.Range("A2:A9"));
        AddConditionalFormat(ws, "A1", "Data!$A$2>5");
        var sparklines = ws.SparklineGroups.Add("B1", "Data!B2:F2");

        data.Row(1).InsertRowsAbove(3);

        Assert.AreEqual("A1:A1 Data!$A$5:$A$12", GetDataValidations(ws));
        Assert.AreEqual("A1:A1 Data!$A$5>5", GetConditionalFormats(ws));
        Assert.AreEqual("Data!B5:F5", sparklines.Single().SourceData.RangeAddress.ToStringRelative(true));

        data.Name = "New data";

        Assert.AreEqual("A1:A1 'New data'!$A$5:$A$12", GetDataValidations(ws));
        Assert.AreEqual("A1:A1 'New data'!$A$5>5", GetConditionalFormats(ws));
        Assert.AreEqual("'New data'!B5:F5", sparklines.Single().SourceData.RangeAddress.ToStringRelative(true));

        data.Rows(1, 20).Delete();

        Assert.AreEqual("A1:A1 #REF!", GetDataValidations(ws));
        Assert.AreEqual("A1:A1 #REF!>5", GetConditionalFormats(ws));
    }

    [TestCase("\"A1,B1\"")]
    [TestCase("Yes,No, 100 %")]
    [TestCase("5")]
    [TestCase("")]
    [TestCase(" = ")]
    public void Data_validation_keeps_a_text_or_a_number(string value)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:A5").CreateDataValidation().List(value);

        ws.Row(1).InsertRowsAbove(1);
        ws.Cell("A2").Clear();
        ws.Name = "New";

        Assert.AreEqual(value, ws.DataValidations.Single().Value);
        Assert.AreEqual("A3:A6", ws.DataValidations.Single().Ranges.ToSpaceList());
    }

    [Test]
    public void Data_validation_formula_can_start_with_an_equal_sign()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var validation = ws.Range("A1:A5").CreateDataValidation();
        validation.WholeNumber.Between("=B1", "=$C$1");

        ws.Rows(1, 1).Delete();
        ws.Row(1).InsertRowsAbove(1);

        Assert.AreEqual("=B2", validation.MinValue);
        Assert.AreEqual("=#REF!", validation.MaxValue);
    }

    [Test]
    public void Shift_can_make_a_formula_longer_than_the_limit_of_a_new_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var formula = "LEN(\"" + new string('x', 200) + "\")>A9+A9+A9+A9+A9+A9+A9+A9+A9+A9+A9+A9";
        Assert.That(formula.Length, Is.LessThan(255));
        AddDataValidation(ws, "A1", formula);

        ws.Row(1).InsertRowsAbove(100000);

        Assert.AreEqual("A100001:A100001 " + formula.Replace("A9", "A100009"), GetDataValidations(ws));
    }

    [Test]
    public void Invalid_loaded_formula_does_not_stop_a_change()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        AddConditionalFormat(ws, "A1:A5", "B1>5");
        ws.ConditionalFormats.Single<XLConditionalFormat>().Values[1] = new XLFormula("B1>(") { IsFormula = true };
        ws.SparklineGroupsInternal.Add().SetSparkline(new Point(1, 7), "B1>(");

        ws.Row(1).InsertRowsAbove(1);
        ws.Cell("A2").Clear();
        ws.Name = "New";

        Assert.AreEqual("A3:A6 B1>(", GetConditionalFormats(ws));
        Assert.AreEqual("G2", ws.SparklineGroups.Single().Single().Location.Address.ToString());
    }

    [Test]
    public void Save_joins_only_data_validations_with_the_same_meaning()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").CreateDataValidation().Custom("B1>5");
        ws.Cell("A2").CreateDataValidation().Custom("B1>5");
        ws.Cell("D2").CreateDataValidation().Custom("F2>5");
        ws.Cell("D1").CreateDataValidation().Custom("F1>5");
        ws.Range("G5:G6").CreateDataValidation().Custom("$B$1>5");
        ws.Range("G1:G2").CreateDataValidation().Custom("$B$1>5");

        CollectionAssert.AreEqual(new[] { "A1:A1 B1>5", "A2:A2 B1>5", "D1:D2 F1>5", "G1:G2 G5:G6 $B$1>5" }, SaveAndReadDataValidations(wb));
    }

    [TestCase(true)]
    [TestCase(false)]
    public void Load_and_save_keep_a_data_validation_with_many_areas(bool consolidate)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            wb.AddWorksheet("Other");
            AddDataValidation(ws, "D5:D6 A1:A3", "E5>5");
            var otherSheetList = ws.Range("H5:H6").CreateDataValidation();
            otherSheetList.AddRange(ws.Range("H1:H1"));
            otherSheetList.List("Other!B5:B7");
            wb.SaveAs(ms, new SaveOptions { ConsolidateDataValidationRanges = false, ValidatePackage = true });
        }

        CollectionAssert.AreEqual(new[] { "D5:D6 A1:A3 E5>5" }, ReadDataValidations(ms));

        using (var wb = new XLWorkbook(ms))
        {
            Assert.AreEqual("D5:D6 E5>5 | A1:A3 B1>5 | H5:H6 Other!B5:B7 | H1:H1 Other!B1:B3", GetDataValidations(wb.Worksheet(1)));
            wb.SaveAs(ms, new SaveOptions { ConsolidateDataValidationRanges = consolidate, ValidatePackage = true });
        }

        var expected = consolidate ? new[] { "A1:A3 D5:D6 B1>5" } : new[] { "D5:D6 E5>5", "A1:A3 B1>5" };
        CollectionAssert.AreEqual(expected, ReadDataValidations(ms));
    }

    [Test]
    public void Save_writes_the_first_area_of_a_conditional_format_first()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddConditionalFormat(ws, "D5:D6 A1:A3", "E5>5");

        using var ms = new MemoryStream();
        wb.SaveAs(ms, new SaveOptions { ConsolidateConditionalFormatRanges = false, ValidatePackage = true });
        using var document = SpreadsheetDocument.Open(ms, false);
        var format = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Elements<ConditionalFormatting>().Single();

        Assert.AreEqual("D5:D6 A1:A3", format.SequenceOfReferences!.InnerText);
        Assert.AreEqual("E5>5", format.Descendants<Formula>().Single().Text);
    }

    [Test]
    public void Copy_of_a_sheet_keeps_a_data_validation_with_many_areas()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddDataValidation(ws, "D5:D6 A1:A3", "E5>5");

        Assert.AreEqual("A1:A3 D5:D6 B1>5", GetDataValidations(ws.CopyTo("Copy")));
    }

    private static void AddConditionalFormat(IXLWorksheet ws, string areas, string formula)
    {
        var format = new XLConditionalFormat((XLWorksheet)ws, ParseAreas(areas));
        format.WhenIsTrue(formula).Fill.SetBackgroundColor(XLColor.Red);
        ws.ConditionalFormats.Add(format);
    }

    private static void AddDataValidation(IXLWorksheet ws, string areas, string formula)
    {
        var validation = ws.Range(areas.Split(' ')[0]).CreateDataValidation();
        foreach (var area in areas.Split(' ').Skip(1))
            validation.AddRange(ws.Range(area));

        validation.Custom(formula);
    }

    private static XLAreaList ParseAreas(string areas)
    {
        return new XLAreaList(areas.Split(' ').Select(area => Area.Parse(area)).ToList());
    }

    private static string GetConditionalFormats(IXLWorksheet ws)
    {
        return string.Join(" | ", ((XLWorksheet)ws).ConditionalFormats
            .Select<XLConditionalFormat, string>(cf => GetText(cf.Areas, cf.Values[1]!.Value)));
    }

    private static string GetDataValidations(IXLWorksheet ws)
    {
        return string.Join(" | ", ((XLWorksheet)ws).DataValidations
            .Select<XLDataValidation, string>(dv => GetText(dv.Areas, dv.Value)));
    }

    private static string GetText(XLAreaList areas, string formula)
    {
        var references = areas.Select(area => $"{area.FirstPoint}:{area.LastPoint}");
        return $"{string.Join(" ", references)} {formula}";
    }

    private static List<string> SaveAndReadDataValidations(XLWorkbook wb)
    {
        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        return ReadDataValidations(ms);
    }

    private static List<string> ReadDataValidations(Stream stream)
    {
        using var document = SpreadsheetDocument.Open(stream, false);
        return document.WorkbookPart!.WorksheetParts
            .SelectMany(part => part.Worksheet!.Descendants<DataValidation>())
            .Select(dv => $"{dv.SequenceOfReferences!.InnerText} {dv.Formula1!.Text}")
            .ToList();
    }
}
