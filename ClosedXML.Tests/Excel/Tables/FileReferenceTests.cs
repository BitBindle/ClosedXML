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
    [TestCase("COUNTA('[@a]'!A1,T['@a])", "COUNTA('[@a]'!A1,T[[@a]])")]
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

    [TestCase("[@Number]*RC[-1]", "[[#This Row],[Number]]*A2")]
    [TestCase("[@[Two words]]", "[[#This Row],[Two words]]")]
    [TestCase("SUM(T[@[Number]:[Two words]])", "SUM(T[[#This Row],[Number]:[Two words]])")]
    [Issue("481")]
    public void Formula_in_the_R1C1_notation_has_the_form_of_a_file_for_this_row(string formula, string expected)
    {
        using var wb = CreateTable();
        var ws = wb.Worksheet(1);

        ws.Cell("B2").FormulaR1C1 = formula;

        Assert.AreEqual(expected, ws.Cell("B2").FormulaA1);
        var field = ws.Table("T").SetShowTotalsRow().Field("Two words");
        field.TotalsRowFormulaR1C1 = formula;
        Assert.AreEqual(expected.Replace("A2", "A4"), field.TotalsRowFormulaA1);
    }

    [Test]
    [Issue("481")]
    public void Total_with_a_function_uses_a_column_whose_name_starts_with_the_operator()
    {
        using var wb = CreateTableWithOperatorInNames();
        var table = wb.Worksheet(1).Table("T").SetShowTotalsRow();

        table.Field("@x").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("a@b").TotalsRowFunction = XLTotalsRowFunction.Sum;

        AssertTotals(wb);
        using var file = PackageEditor.Save(wb);
        CollectionAssert.IsSubsetOf(new[] { "SUBTOTAL(109,T[@x])", "SUBTOTAL(109,T[a@b])" }, ReadTexts(file, "xl/worksheets/sheet1.xml", "f"));
        using var loaded = new XLWorkbook(file);
        AssertTotals(loaded);

        static void AssertTotals(XLWorkbook wb)
        {
            wb.RecalculateAllFormulas();
            var ws = wb.Worksheet(1);
            Assert.AreEqual(XLTotalsRowFunction.Sum, ws.Table("T").Field("@x").TotalsRowFunction);
            Assert.AreEqual((XLCellValue)30, ws.Cell("B4").Value);
            Assert.AreEqual((XLCellValue)300, ws.Cell("C4").Value);
        }
    }

    [Test]
    [Issue("481")]
    public void Rename_to_a_name_that_starts_with_the_operator_keeps_the_column()
    {
        using var wb = CreateTableWithOperatorInNames();
        var ws = wb.Worksheet(1);
        ws.Cell("E1").FormulaA1 = "SUM(T[x])";
        ws.Cell("E2").FormulaA1 = "SUM(T[a'@b],T[a@b])";
        ws.Cell("E3").FormulaA1 = "SUM(T['@x])";

        ws.Table("T").Field("x").Name = "@y";
        ws.Table("T").Field("a@b").Name = "[@c]";
        ws.Table("T").Field("@x").Name = "z";

        AssertFormulas(ws);
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        AssertFormulas(loaded.Worksheet(1));

        static void AssertFormulas(IXLWorksheet ws)
        {
            ws.RecalculateAllFormulas();
            var cells = new[] { "E1", "E2", "E3" }.Select(address => ws.Cell(address)).ToArray();
            CollectionAssert.AreEqual(new[] { "SUM(T[[@y]])", "SUM(T['[@c']],T['[@c']])", "SUM(T[z])" }, cells.Select(cell => cell.FormulaA1));
            CollectionAssert.AreEqual(new XLCellValue[] { 3, 600, 30 }, cells.Select(cell => cell.Value));
        }
    }

    // The table has the columns x, @x and a@b. The formula is in the row with the numbers 1, 10 and 100.
    [TestCase("SUM(T['@x])&\"['@x]\"", "SUM(T[[@x]])&\"['@x]\"", "30['@x]")]
    [TestCase("SUM(T[[@x]])", "SUM(T[[@x]])", 30)] // the text that FormulaA1 returns for the column @x
    [TestCase("SUM(T[['@x]])", "SUM(T[[@x]])", 30)]
    [TestCase("SUM(T[@x])", "SUM(T[[#This Row],[x]])", 1)]
    [TestCase("T[@[x]]", "T[[#This Row],[x]]", 1)]
    [TestCase("T[@'@x]", "T[[#This Row],[@x]]", 10)]
    [TestCase("T[@['@x]]", "T[[#This Row],[@x]]", 10)]
    [TestCase("T[@a'@b]", "T[[#This Row],[a@b]]", 100)]
    [TestCase("SUM(T[[x]:['@x]])", "SUM(T[[x]:[@x]])", 33)]
    [Issue("481")]
    public void Operator_is_different_from_a_column_whose_name_starts_with_it(string formula, string expected, object value)
    {
        using var wb = CreateTableWithOperatorInNames();
        var ws = wb.Worksheet(1);

        ws.Cell("E2").FormulaA1 = formula;

        Assert.AreEqual(expected, ws.Cell("E2").FormulaA1);
        Assert.AreEqual(XLCellValue.FromObject(value), ws.Cell("E2").Value);
        ws.Cell("E2").FormulaA1 = expected;
        Assert.AreEqual(expected, ws.Cell("E2").FormulaA1);
        ws.Cell("E2").CopyTo("E3");
        Assert.AreEqual(expected, ws.Cell("E3").FormulaA1);
        ws.Cell("E2").FormulaR1C1 = formula;
        Assert.AreEqual(expected, ws.Cell("E2").FormulaA1);
        Assert.AreEqual(expected, ws.Cell("E2").FormulaR1C1);
    }

    [TestCase("[@x]", 1)]
    [TestCase("SUM(['@x])", 30)]
    [Issue("481")]
    public void Array_formula_defined_name_and_evaluation_have_the_operator(string reference, double expected)
    {
        using var wb = CreateTableWithOperatorInNames();
        var ws = wb.Worksheet(1);
        ws.Range("C2").FormulaArrayA1 = reference;
        wb.DefinedNames.Add("Name", reference.Replace("[", "T["));
        ws.Cell("E2").FormulaA1 = "Name";

        Assert.AreEqual((XLCellValue)expected, ws.Cell("C2").Value);
        Assert.AreEqual((XLCellValue)expected, ws.Cell("E2").Value);
        Assert.AreEqual((XLCellValue)expected, ws.Evaluate(reference, "A2"));
    }

    [TestCase("INDIRECT(\"T[@x]\")", 1)]
    [TestCase("SUM(INDIRECT(\"T['@x]\"))", 30)]
    [TestCase("SUM(INDIRECT(\"T[['@x]]\"))", 30)]
    [TestCase("SUM(INDIRECT(\"T[[@x]]\"))", XLError.CellReference)]
    [TestCase("SUM(INDIRECT(\"T[[x]:[@x]]\"))", XLError.CellReference)] // Not recorded
    [TestCase("SUM(INDIRECT(\"T[x]\"))", 3)] // Not recorded
    [Issue("481")]
    public void Text_of_a_reference_has_the_operator(string formula, object expected)
    {
        using var wb = CreateTableWithOperatorInNames();

        wb.Worksheet(1).Cell("E2").FormulaA1 = formula;

        Assert.AreEqual(XLCellValue.FromObject(expected), wb.Worksheet(1).Cell("E2").Value);
    }

    // FORMULATEXT gives the text that a user writes. The results of Excel are not recorded.
    [TestCase("SUM(T['@x])")]
    [TestCase("SUM(T[[x]:['@x]])")]
    [TestCase("SUM(T[['@x]:[x]])")]
    [TestCase("SUM(T[['@x]:x])")]
    [TestCase("SUM(T[[#Data],['@x]])")]
    [TestCase("SUM(T[a'@b])")]
    [TestCase("T[@['@x]]")]
    [TestCase("T[@x]")]
    [Issue("481")]
    public void Formula_text_has_an_apostrophe_before_the_operator_in_a_column_name(string formula)
    {
        using var wb = CreateTableWithOperatorInNames();
        var ws = wb.Worksheet(1);
        ws.Cell("E2").FormulaA1 = formula;
        ws.Cell("F2").FormulaA1 = "FORMULATEXT(E2)";

        Assert.AreEqual("=" + formula, ws.Cell("F2").Value);
    }

    [Test]
    [Issue("481")]
    public void Column_in_a_file_can_start_with_the_operator([Values("T[@x]", "T['@x]", "T[[@x]]")] string reference)
    {
        // Excel writes the first text. The other texts are not recorded.
        using var wb = CreateTableWithOperatorInNames();
        wb.Worksheet(1).Cell("E2").FormulaA1 = "SUM(T[['@x]],F2#)";
        wb.Worksheet(1).Cell("F2").SetDynamicFormulaA1("{1;2}");
        using var file = PackageEditor.Save(wb);
        using var changed = PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml => xml.Replace("T[@x]", reference));

        using var loaded = new XLWorkbook(changed);
        loaded.RecalculateAllFormulas();

        Assert.AreEqual("SUM(T[[@x]],F2#)", loaded.Worksheet(1).Cell("E2").FormulaA1);
        Assert.AreEqual((XLCellValue)33, loaded.Worksheet(1).Cell("E2").Value);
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
    [TestCase("COUNTA(T['@a],[Number],\"T[[@a]]\")", "COUNTA(T[@a],T[Number],\"T[[@a]]\")")] // Excel writes T[@a] for the column @a
    [TestCase("SUM(T[['@a]:[Number]],T[@['@a]])", "SUM(T[[@a]:[Number]],T[[#This Row],[@a]])")] // Not recorded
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
    /// Creates the table T in A1:C3 with the columns x, @x and a@b.
    /// </summary>
    private static XLWorkbook CreateTableWithOperatorInNames()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new object[] { "x", "@x", "a@b" }, [1, 10, 100], [2, 20, 200] });
        ws.Range("A1:C3").CreateTable("T");
        return wb;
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
