#nullable enable

using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine.Visitors;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// The structured references that a user writes in the short form of the formula bar, e.g. <c>[@Number]</c>. A file has the
/// form <c>T[[#This Row],[Number]]</c>. Excel 16 repairs a file with the short form and removes the table.
/// </summary>
[TestFixture]
public class FileReferenceTests
{
    [TestCase("[@Number]*2", "[[#This Row],[Number]]*2")]
    [TestCase("T[@Number]*2", "T[[#This Row],[Number]]*2")]
    [TestCase("[@[Two words]]", "[[#This Row],[Two words]]")]
    [TestCase("[@[Number]]", "[[#This Row],[Number]]")]
    [TestCase("SUM([@[Number]:[Two words]])", "SUM([[#This Row],[Number]:[Two words]])")]
    [TestCase("SUM(T[@[Number]:[Number]])", "SUM(T[[#This Row],[Number]:[Number]])")]
    [TestCase("COLUMNS([@])", "COLUMNS([#This Row])")]
    [TestCase("[@a'[b]", "[[#This Row],[a'[b]]")]
    [TestCase("[@Number]+T[@Number]", "[[#This Row],[Number]]+T[[#This Row],[Number]]")]
    [TestCase("[@Number]&\"[@Number]\"", "[[#This Row],[Number]]&\"[@Number]\"")]
    [TestCase("COUNTA('[@a]'!A1,T['@a])", "COUNTA('[@a]'!A1,T['@a])")]
    [TestCase("[@Number", "[@Number")]
    [TestCase("[@Number]&\"text", "[[#This Row],[Number]]&\"text")]
    [Issue("481")]
    public void Formula_of_a_cell_has_the_form_of_a_file_for_this_row(string formula, string expected)
    {
        using var wb = CreateTable();
        var cell = wb.Worksheet(1).Cell("B2");

        cell.FormulaA1 = formula;

        Assert.AreEqual(expected, cell.FormulaA1);
    }

    [TestCase("[@Number]*2", 4)]
    [TestCase("[@[Two words]]&\"!\"", "y!")]
    [TestCase("COLUMNS([@])", 3)]
    [TestCase("SUM([Number],[@[Number]:[Two words]])", 5)]
    [Issue("481")]
    public void This_row_gives_the_cells_in_the_row_of_the_formula(string formula, object expected)
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);
        ws.Cell("B3").Value = "y";

        ws.Cell("C3").FormulaA1 = formula;

        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("C3").Value);
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate(formula, "C3"));
    }

    // The formula is in the column "Two words" of the table T.
    [TestCase("[@Number]*2", "T[[#This Row],[Number]]*2")]
    [TestCase("SUM([Number])", "SUM(T[Number])")]
    [TestCase("ROWS([#All])", "ROWS(T[#All])")]
    [TestCase("SUM([[Number]:[a'[b]])", "SUM(T[[Number]:[a'[b]])")]
    [TestCase("SUM([Number],T[Number],[@Number])", "SUM(T[Number],T[Number],T[[#This Row],[Number]])")]
    [TestCase("SUM(D1#)+[@Number]", "SUM(_xlfn.ANCHORARRAY(D1))+T[[#This Row],[Number]]")]
    [TestCase("T[[#This Row],[Number]]&\"[Number]\"", "T[[#This Row],[Number]]&\"[Number]\"")]
    [TestCase("[1]Sheet1!A1", "[1]Sheet1!A1")]
    [TestCase("[1]!Name", "[1]!Name")]
    [Issue("481")]
    public void Reference_in_a_file_has_the_name_of_the_table(string formula, string expected)
    {
        using var wb = CreateTable();
        wb.Worksheet(1).Cell("B2").FormulaA1 = formula;

        Assert.AreEqual(expected, SaveFormula(wb));
    }

    [Test]
    [Issue("481")]
    public void Text_that_is_not_a_formula_does_not_get_the_name_of_the_table(
        [Values("SUM('[a]'!A1)", "[Number]+(", "\"text&[Number]", "1+[Number")] string text)
    {
        using var wb = CreateTable();

        Assert.AreEqual(text, TableNameVisitor.AddTableName(text, (XLWorksheet)wb.Worksheet(1), Point.Parse("B2")));
    }

    [Test]
    [Issue("481")]
    public void Reference_without_a_table_name_stays_outside_of_a_table()
    {
        using var wb = CreateTable();
        wb.Worksheet(1).Cell("B9").FormulaA1 = "[@Number]";

        Assert.AreEqual("[[#This Row],[Number]]", SaveFormula(wb));
        Assert.AreEqual(XLError.CellReference, wb.Worksheet(1).Cell("B9").Value);
    }

    [Test]
    [Issue("481")]
    public void Saved_table_has_the_references_of_a_file_and_the_same_values()
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);
        ws.Cell("B2").FormulaA1 = "[@Number]*2";
        ws.Cell("B3").FormulaA1 = "[@Number]*2";
        ws.Range("C2").FormulaArrayA1 = "SUM([Number]*[@Number])";
        ws.Cell("E1").FormulaA1 = "SUM(T[Two words])";
        var table = ws.Table("T");
        table.ShowTotalsRow = true;
        table.Field("Number").TotalsRowFormulaA1 = "SUM([Number])*2";
        wb.DefinedNames.Add("CurrentNumber", "T[@Number]");
        AssertValues(ws);

        using var file = PackageEditor.Save(wb);

        CollectionAssert.AreEquivalent(
            new[]
            {
                "T[[#This Row],[Number]]*2",
                "T[[#This Row],[Number]]*2",
                "SUM(T[Number]*T[[#This Row],[Number]])",
                "SUM(T[Two words])",
                "SUM(T[Number])*2"
            },
            ReadTexts(file, "xl/worksheets/sheet1.xml", "f"));
        CollectionAssert.AreEqual(new[] { "SUM(T[Number])*2" }, ReadTexts(file, "xl/tables/table1.xml", "totalsRowFormula"));
        CollectionAssert.AreEqual(new[] { "T[[#This Row],[Number]]*2" }, ReadTexts(file, "xl/tables/table1.xml", "calculatedColumnFormula"));
        CollectionAssert.AreEqual(new[] { "T[[#This Row],[Number]]" }, ReadTexts(file, "xl/workbook.xml", "definedName"));

        using var loaded = new XLWorkbook(file);
        loaded.RecalculateAllFormulas();
        AssertValues(loaded.Worksheet(1));

        static void AssertValues(IXLWorksheet ws)
        {
            CollectionAssert.AreEqual(
                new XLCellValue[] { 2, 4, 3, 6, 6 },
                new[] { "B2", "B3", "C2", "E1", "A4" }.Select(address => ws.Cell(address).Value));
        }
    }

    [Test]
    [Issue("481")]
    public void Load_corrects_the_short_form_in_a_file()
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);
        ws.Cell("B2").FormulaA1 = "[@Number]*2";
        ws.Cell("B3").FormulaA1 = "[@Number]*2";
        using var file = PackageEditor.Save(wb);
        using var sheetFile = PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", ToShortForm);
        using var tableFile = PackageEditor.Edit(sheetFile, "xl/tables/table1.xml", ToShortForm);

        using var loaded = new XLWorkbook(tableFile);
        loaded.RecalculateAllFormulas();

        Assert.AreEqual(4, loaded.Worksheet(1).Cell("B3").Value);
        using var saved = PackageEditor.Save(loaded);
        CollectionAssert.AreEqual(new[] { "T[[#This Row],[Number]]*2", "T[[#This Row],[Number]]*2" }, ReadTexts(saved, "xl/worksheets/sheet1.xml", "f"));
        CollectionAssert.AreEqual(new[] { "T[[#This Row],[Number]]*2" }, ReadTexts(saved, "xl/tables/table1.xml", "calculatedColumnFormula"));

        static string ToShortForm(string xml)
        {
            StringAssert.Contains("T[[#This Row],[Number]]", xml);
            return xml.Replace("T[[#This Row],[Number]]", "[@Number]");
        }
    }

    private static string SaveFormula(XLWorkbook wb)
    {
        using var file = PackageEditor.Save(wb);
        return ReadTexts(file, "xl/worksheets/sheet1.xml", "f").Single();
    }

    private static string[] ReadTexts(MemoryStream file, string partPath, string element)
    {
        return PackageEditor.Read(file, partPath).Descendants().Where(x => x.Name.LocalName == element).Select(x => x.Value).ToArray();
    }

    /// <summary>
    /// Creates the table T in A1:C3 with the columns Number, Two words and a[b.
    /// </summary>
    private static XLWorkbook CreateTable()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new object[] { "Number", "Two words", "a[b" }, [1], [2] });
        ws.Range("A1:C3").CreateTable("T");
        return wb;
    }
}
