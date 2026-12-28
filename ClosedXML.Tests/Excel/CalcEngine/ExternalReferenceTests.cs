using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The file of a workbook has the values of a different workbook that its formulas use.
/// </summary>
[TestFixture]
[Issue("382")]
[SetCulture("en-US")]
public class ExternalReferenceTests
{
    // The cell C1 and the cells of row 2 and 3 in column C and D are not in the file. The name is not in the recorded file.
    private const string Book = """
        <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xxl21" xmlns:xxl21="http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021">
          <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
            <xxl21:alternateUrls><xxl21:absoluteUrl r:id="rId2"/></xxl21:alternateUrls>
            <sheetNames><sheetName val="Sheet1"/><sheetName val="My Sheet"/><sheetName val="Unread"/></sheetNames>
            <definedNames><definedName name="Rate" refersTo="='My Sheet'!$A$1"/><definedName name="Rate" refersTo="=Sheet1!$A$2" sheetId="0"/><definedName name="Lost" refersTo="=#REF!"/><definedName name="Moved" refersTo="=Sheet1!XFD2"/><definedName name="Total" refersTo="=SUM(Sheet1!$A$1:$A$3)"/><definedName name="Hidden"/><definedName name="Unreadable" refersTo="=Sheet1!("/><definedName name="Union" refersTo="=Sheet1!$A$1,Sheet1!$A$3"/></definedNames>
            <sheetDataSet>
              <sheetData sheetId="0">
                <row r="1"><cell r="A1"><v>1</v></cell><cell r="B1" t="str"><v>x</v></cell><cell r="D1"><v>10</v></cell></row>
                <row r="2"><cell r="A2"><v>2</v></cell><cell r="B2" t="b"><v>1</v></cell></row>
                <row r="3"><cell r="A3"><v>3</v></cell><cell r="B3" t="e"><v>#N/A</v></cell></row>
              </sheetData>
              <sheetData sheetId="1"><row r="1"><cell r="A1"><v>10</v></cell><cell r="B1" t="b"><v>0</v></cell><cell r="C1" t="str"><v>a_x0041_</v></cell><cell r="D1" t="str"/></row></sheetData>
            </sheetDataSet>
          </externalBook>
        </externalLink>
        """;

    private const string NotRefreshedBook = """
        <externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
            <sheetNames><sheetName val="Sheet1"/></sheetNames>
            <sheetDataSet><sheetData sheetId="0" refreshError="1"><row r="2"><cell r="A2"/><cell r="B2"><v>5</v></cell></row></sheetData></sheetDataSet>
          </externalBook>
        </externalLink>
        """;

    // The results are from Excel 16.0 with the different workbook closed. The repository DnaCalc/DnaCalc has them.
    [TestCase("[1]Sheet1!A1", "1")]
    [TestCase("[1]Sheet1!B1", "x")]
    [TestCase("[1]Sheet1!B2", "TRUE")]
    [TestCase("[1]Sheet1!B3", "#N/A")]
    [TestCase("[1]Sheet1!C1", "0")]
    [TestCase("[1]Sheet1!D1", "10")]
    [TestCase("'[1]My Sheet'!A1", "10")]
    [TestCase("[1]Sheet1!$A$1", "1")]
    [TestCase("SUM([1]Sheet1!A1:A3)", "6")]
    [TestCase("ROWS([1]Sheet1!A1:A3)", "3")]
    [TestCase("COLUMNS([1]Sheet1!A1:B3)", "2")]
    [TestCase("ISREF([1]Sheet1!A1)", "TRUE")]
    [TestCase("ISREF([1]Sheet1!A1:A3)", "TRUE")]
    [TestCase("INDEX([1]Sheet1!A1:A3,2)", "2")]
    [TestCase("INDEX([1]Sheet1!A1:B3,2,2)", "TRUE")]
    [TestCase("ISREF(INDEX([1]Sheet1!A1:A3,2))", "TRUE")]
    [TestCase("AREAS([1]Sheet1!A1:A3)", "1")]
    [TestCase("AREAS(([1]Sheet1!A1,[1]Sheet1!A3))", "2")]
    [TestCase("SUM(([1]Sheet1!A1,[1]Sheet1!A3))", "4")]
    [TestCase("SUMIF([1]Sheet1!A1:A3,\">1\")", "#VALUE!")]
    [TestCase("COUNTIF([1]Sheet1!A1:A3,\">1\")", "#VALUE!")]
    [TestCase("SUMIFS([1]Sheet1!A1:A3,[1]Sheet1!A1:A3,\">1\")", "#VALUE!")]
    [TestCase("COUNTIFS([1]Sheet1!A1:A3,\">0\")", "#VALUE!")]
    [TestCase("AVERAGEIF([1]Sheet1!A1:A3,\">1\")", "#VALUE!")]
    [TestCase("OFFSET([1]Sheet1!A1,1,0)", "#VALUE!")]
    [TestCase("ISERROR(OFFSET([1]Sheet1!A1,0,0))", "TRUE")]
    [TestCase("CELL(\"address\",[1]Sheet1!A1)", "#N/A")]
    [TestCase("CELL(\"contents\",[1]Sheet1!A2)", "#N/A")]
    [TestCase("ISFORMULA([1]Sheet1!D1)", "#N/A")]
    [TestCase("FORMULATEXT([1]Sheet1!D1)", "#N/A")]
    [TestCase("ISBLANK([1]Sheet1!C1)", "TRUE")]
    [TestCase("COUNTBLANK([1]Sheet1!A1:C3)", "3")]
    [TestCase("COUNTA([1]Sheet1!A1:B3)", "6")]
    [TestCase("COUNT([1]Sheet1!A1:B3)", "3")]
    [TestCase("TYPE([1]Sheet1!A1:A3)", "64")]
    [TestCase("TYPE([1]Sheet1!A1)", "1")]
    [TestCase("COLUMN([1]Sheet1!B1)", "2")]
    [TestCase("ROW([1]Sheet1!A3)", "3")]
    [TestCase("SUMPRODUCT([1]Sheet1!A1:A3)", "6")]
    [TestCase("MATCH(2,[1]Sheet1!A1:A3,0)", "2")]
    [TestCase("VLOOKUP(2,[1]Sheet1!A1:B3,2,0)", "TRUE")]
    [TestCase("HLOOKUP(1,[1]Sheet1!A1:B3,2,0)", "2")]
    [TestCase("N([1]Sheet1!A1)", "1")]
    [TestCase("T([1]Sheet1!B1)", "x")]
    [TestCase("SUBTOTAL(9,[1]Sheet1!A1:A3)", "6")]
    [TestCase("AGGREGATE(9,6,[1]Sheet1!A1:B3)", "6")]
    [TestCase("ISNA([1]Sheet1!B3)", "TRUE")]
    [TestCase("SUM([1]Sheet1!A1:A3,'[1]My Sheet'!A1)", "16")]
    [TestCase("[1]Sheet1!A1+[1]Sheet1!A2", "3")]
    [TestCase("ROWS(INDEX([1]Sheet1!A1:A3,0))", "3")]
    [TestCase("CHOOSE(2,[1]Sheet1!A1,[1]Sheet1!A2)", "2")]
    [TestCase("SUM(IF(TRUE,[1]Sheet1!A1:A3))", "6")]
    [TestCase("ISREF(IF(TRUE,[1]Sheet1!A1))", "TRUE")]
    [TestCase("ISREF(CHOOSE(1,[1]Sheet1!A1))", "TRUE")]
    [TestCase("AVERAGE([1]Sheet1!A1:A3)", "2")]
    [TestCase("MIN([1]Sheet1!A1:A3)", "1")]
    [TestCase("SUM([1]Sheet1!A1:A3*2)", "12")]
    [TestCase("SUMPRODUCT(([1]Sheet1!A1:A3>1)*[1]Sheet1!A1:A3)", "5")]
    [TestCase("LET(r,[1]Sheet1!A1:A3,SUM(r))", "6")]
    [TestCase("LET(r,[1]Sheet1!A1:A3,ROWS(r))", "3")]
    [TestCase("SUM([1]Sheet1!A:A)", "6")]
    [TestCase("ROWS([1]Sheet1!A:A)", "1048576")]
    [TestCase("SUM([1]Sheet1!A1,[1]Sheet1!A3)", "4")]
    [TestCase("ExtCell", "2")]
    [TestCase("SUM(ExtRange)", "6")]
    [TestCase("ROWS(ExtRange)", "3")]
    [TestCase("ExtSum", "6")]
    [TestCase("ISREF(ExtCell)", "TRUE")]
    [TestCase("INDEX(ExtRange,3)", "3")]
    [TestCase("INDIRECT(\"[1]Sheet1!A1\")", "#REF!")]
    [TestCase("[2]Sheet1!A1", "#REF!")]
    [TestCase("[1]Sheet1!A1:A3", "1;2;3")]
    [TestCase("[1]Sheet1!A1:A3*2", "2;4;6")]
    [TestCase("TRANSPOSE([1]Sheet1!A1:A3)", "1|2|3")]
    [TestCase("DSUM([1]Sheet1!A1:B3,1,A8:A9)", "#VALUE!")]
    [TestCase("DCOUNTA(A8:A9,1,[1]Sheet1!A1:A2)", "#VALUE!")]
    public void Formula_uses_the_values_of_the_file(string formula, string expected)
    {
        using var wb = CreateWorkbook(Book, NotRefreshedBook);

        Assert.AreEqual(expected, Calculate(wb, formula));
    }

    // The results follow the known rules for a similar formula.
    [TestCase("SUM([2]Sheet1!A2)", "0")]
    [TestCase("ISFORMULA([1]Sheet1!A1:A3)", "#N/A;#N/A;#N/A")]
    [TestCase("FORMULATEXT([1]Sheet1!A1:A3)", "#N/A;#N/A;#N/A")]
    [TestCase("[1]!Rate", "10")]
    [TestCase("[1]Sheet1!Rate", "2")]
    [TestCase("'[1]My Sheet'!Rate", "10")]
    [TestCase("[1]!Lost", "#REF!")]
    // The relative references of a name move with the formula cell C1. No result of Excel is recorded for a different workbook.
    [TestCase("[1]!Moved", "TRUE")]
    [TestCase("ExtMoved", "TRUE")]
    [TestCase("INDIRECT(\"[1]!Rate\")", "#REF!")]
    [TestCase("INDIRECT(\"ExtCell\")", "2")]
    [TestCase("SUM('[1]Sheet1:My Sheet'!A1:A2)", "13")]
    [TestCase("'[1]My Sheet'!C1&'[1]My Sheet'!B1", "aAFALSE")]
    [TestCase("[2]Sheet1!B2", "5")]
    [TestCase("SUM([2]Sheet1!A2:B2)", "5")]
    [TestCase("SUM([2]Sheet1!A1:B2)", "#REF!")]
    [TestCase("COUNTIF(A8:A9,[1]Sheet1!A1)", "0")]
    [TestCase("MAXIFS([1]Sheet1!A1:A3,[1]Sheet1!A1:A3,1)", "#VALUE!")]
    [TestCase("SUMIF(A8:A9,1,[1]Sheet1!A1:A2)", "#VALUE!")]
    [TestCase("COUNTIF(INDIRECT(\"ExtRange\"),\">1\")", "#VALUE!")]
    [TestCase("COUNTIF(INDIRECT({\"ExtRange\"}),\">1\")", "#VALUE!")]
    [TestCase("COUNTIF(INDIRECT({\"ExtRange\",\"A8:A9\"}),\">1\")", "#VALUE!|0")]
    [TestCase("ISBLANK('[1]My Sheet'!D1)&LEN('[1]My Sheet'!D1)", "FALSE0")]
    public void Name_and_range_of_sheets_use_the_values_of_the_file(string formula, string expected)
    {
        using var wb = CreateWorkbook(Book, NotRefreshedBook);

        Assert.AreEqual(expected, Calculate(wb, formula));
    }

    [TestCase("[3]Sheet1!A1")] // The workbook has two links
    [TestCase("[0]!Rate")]
    [TestCase("[1]Other!A1")]
    [TestCase("[1]Sheet1:Other!A1")]
    [TestCase("[1]Other!Rate")]
    [TestCase("[1]Unread!A1")] // The sheet has no values
    [TestCase("[1]!Total")] // Excel gives only the reference of a name
    [TestCase("[1]!Hidden")]
    [TestCase("[1]!Unreadable")]
    [TestCase("[1]!Union")]
    [TestCase("[1]!Other")]
    public void Reference_without_values_can_not_be_calculated(string formula)
    {
        using var wb = CreateWorkbook(Book, NotRefreshedBook);

        Assert.That(() => Calculate(wb, formula), Throws.TypeOf<NotImplementedException>());
    }

    [TestCase("<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><ddeLink ddeService=\"a\" ddeTopic=\"b\"/></externalLink>")]
    [TestCase("<externalLink")]
    [TestCase("<other/>")]
    [TestCase("Sheet1", "Sheet:1")] // The name is not valid
    [TestCase("t=\"b\"", "t=\"s\"")]
    [TestCase("<v>1</v>", "<v>one</v>")]
    [TestCase("sheetId=\"1\"", "sheetId=\"7\"")]
    [TestCase("<cell r=\"A1\">", "<cell>")]
    public void Link_that_is_not_readable_does_not_stop_the_load(string part, string replacement = null)
    {
        using var wb = CreateWorkbook(replacement is null ? part : Book.Replace(part, replacement));

        Assert.That(() => Calculate(wb, "[1]Sheet1!A1"), Throws.TypeOf<NotImplementedException>());
    }

    [Test]
    public void Reference_to_a_missing_part_does_not_stop_the_load()
    {
        using var stream = CreateFile(Book);
        using (var document = SpreadsheetDocument.Open(stream, true))
            document.WorkbookPart!.Workbook!.ExternalReferences!.Elements<ExternalReference>().Single().Id = "missing";

        using var wb = new XLWorkbook(stream);

        Assert.That(() => Calculate(wb, "[1]Sheet1!A1"), Throws.TypeOf<NotImplementedException>());
    }

    [Test]
    public void Name_can_have_an_index_without_a_sheet()
    {
        using var wb = CreateWorkbook(Book.Replace("sheetId=\"0\"/>", "sheetId=\"4294967295\"/>"));

        Assert.AreEqual("1", Calculate(wb, "[1]Sheet1!A1"));
        Assert.AreEqual("10", Calculate(wb, "[1]Sheet1!Rate"));
    }

    [Test]
    public void Evaluate_formula_gives_values_instead_of_ranges_of_the_different_workbook()
    {
        using var wb = CreateWorkbook(Book);
        var ws = wb.Worksheet(1);

        Assert.AreEqual((XLCellValue)2, ws.EvaluateFormula("[1]Sheet1!A2").Value);
        Assert.AreEqual((XLCellValue)Blank.Value, ws.EvaluateFormula("[1]Sheet1!C1").Value);
        CollectionAssert.AreEqual(new XLCellValue[,] { { 1, "x" }, { 2, true } }, ws.EvaluateFormula("[1]Sheet1!A1:B2").Array);
        Assert.AreEqual((XLCellValue)XLError.NumberInvalid, ws.EvaluateFormula("[1]Sheet1!A:XFD").Value);
    }

    [TestCase("'[1]Sheet1:My Sheet'!A1", XLError.CellReference)]
    [TestCase("([1]Sheet1!A1,[1]Sheet1!B1)", XLError.IncompatibleValue)]
    public void Reference_with_several_areas_is_the_same_error_as_in_a_cell(string formula, XLError expected)
    {
        using var wb = CreateWorkbook(Book);
        var ws = wb.Worksheet(1);
        ws.Cell("D1").FormulaA1 = formula;
        ws.Cell("E1").SetDynamicFormulaA1(formula);

        Assert.AreEqual((XLCellValue)expected, ws.EvaluateFormula(formula).Value);
        Assert.AreEqual((XLCellValue)expected, ws.Cell("D1").Value);
        Assert.AreEqual((XLCellValue)expected, ws.Cell("E1").Value);
    }

    [TestCase("<v>1</v>", "<v/>")]
    [TestCase("<v>1</v>", "<v>1E999</v>")]
    [TestCase("<v>#N/A</v>", "<v>#UNKNOWN!</v>")]
    public void Value_that_is_not_readable_stops_only_the_formulas_with_its_sheet(string value, string replacement)
    {
        using var wb = CreateWorkbook(Book.Replace(value, replacement));

        Assert.AreEqual("10", Calculate(wb, "'[1]My Sheet'!A1"));
        Assert.That(() => Calculate(wb, "[1]Sheet1!A2"), Throws.TypeOf<NotImplementedException>());
    }

    [TestCase("Rate", "[1]!Rate")]
    [TestCase("Rate", "[1]Sheet1!Rate")]
    [TestCase("ExtCell", "ExtCell")]
    public void Filter_blocks_a_name_of_a_different_workbook(string blockedName, string formula)
    {
        var options = new LoadOptions { CalculationNameFilter = (sheet, name) => sheet is not null || name != blockedName };
        using var wb = CreateWorkbook(options, Book);
        var ws = wb.Worksheet(1);
        ws.Cell("D1").FormulaA1 = formula;

        Assert.That(() => ws.Cell("D1").Value, Throws.InvalidOperationException.With.Message.Contains(blockedName));
    }

    [Test]
    public void Save_keeps_the_values()
    {
        using var stream = new MemoryStream();
        using (var wb = CreateWorkbook(Book, NotRefreshedBook))
        {
            wb.Worksheet(1).Cell("C1").FormulaA1 = "SUM([1]Sheet1!A1:A3)";
            wb.SaveAs(stream);
        }

        using var loaded = new XLWorkbook(stream);

        Assert.AreEqual(6, loaded.Worksheet(1).Cell("C1").Value);
        Assert.AreEqual(1, loaded.Worksheets.Count);
    }

    // The input cell and the spill range are in a sheet with the same name as a sheet of the different workbook.
    [TestCase("[1]Sheet1!A1", "1")]
    [TestCase("SUM([1]Sheet1!A1:A3)", "6")]
    [TestCase("SUM([1]Sheet1!A:A)", "6")]
    [TestCase("COUNTA([1]Sheet1!A1:B3)", "6")]
    [TestCase("[1]Sheet1!A1+A1", "3")]
    [TestCase("SUM([1]Sheet1!A1:A3,A1:A3)", "308")]
    public void Data_table_does_not_change_values_of_different_workbook(string formula, string expected)
    {
        using var wb = CreateWorkbook(Book);
        var ws = (XLWorksheet)wb.Worksheet("Sheet1");
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").SetDynamicFormulaA1("100*SEQUENCE(A1)");
        ws.Cell("D2").FormulaA1 = formula;
        ws.Cell("C3").Value = 2;
        var table = XLCellFormula.DataTable1D(Area.Parse("D3:D3"), Point.Parse("A1"), false, false);
        table.IsDirty = true;
        ws.SetDataTable(table);

        Assert.AreEqual(expected, ws.Cell("D3").Value.ToString());
    }

    private static string Calculate(XLWorkbook wb, string formula)
    {
        var ws = wb.Worksheet(1);
        ws.Cell("C1").SetDynamicFormulaA1(formula);
        wb.RecalculateAllFormulas();
        return SpilledText.Get(ws, "C1");
    }

    private static XLWorkbook CreateWorkbook(params string[] links) => CreateWorkbook(new LoadOptions(), links);

    private static XLWorkbook CreateWorkbook(LoadOptions options, params string[] links)
    {
        // A save reads the file again.
        var wb = new XLWorkbook(CreateFile(links), options);
        wb.DefinedNames.Add("ExtCell", "[1]Sheet1!$A$2");
        wb.DefinedNames.Add("ExtMoved", "[1]Sheet1!XFD2");
        wb.DefinedNames.Add("ExtRange", "[1]Sheet1!$A$1:$A$3");
        wb.DefinedNames.Add("ExtSum", "SUM([1]Sheet1!$A$1:$A$3)");
        return wb;
    }

    private static MemoryStream CreateFile(params string[] links)
    {
        var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet();
            wb.SaveAs(stream);
        }

        using var document = SpreadsheetDocument.Open(stream, true);
        var workbookPart = document.WorkbookPart!;
        var references = new ExternalReferences();
        foreach (var link in links)
        {
            var part = workbookPart.AddNewPart<ExternalWorkbookPart>();
            using var content = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(link));
            part.FeedData(content);
            references.AppendChild(new ExternalReference { Id = workbookPart.GetIdOfPart(part) });
        }

        workbookPart.Workbook!.InsertAfter(references, workbookPart.Workbook.Sheets);
        return stream;
    }
}
