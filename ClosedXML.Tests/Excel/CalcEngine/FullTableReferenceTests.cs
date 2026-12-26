using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Tests for the name of a table without brackets. A file has <c>T[]</c> for the data of the table <c>T</c>.
/// </summary>
[TestFixture]
[Issue("341")]
public class FullTableReferenceTests
{
    [TestCase("SUM(T)", "SUM(T[])", 6)]
    [TestCase("SUM( t , 1 )", "SUM( t[] , 1 )", 7)]
    [TestCase("ROWS(T)&\"T\"", "ROWS(T[])&\"T\"", "3T")]
    [TestCase("SUM(T Sheet1!A3:A9)", "SUM(T[] Sheet1!A3:A9)", 5)]
    [TestCase("SUM(T[A])+ROWS(T)", "SUM(T[A])+ROWS(T[])", 9)]
    [TestCase("SUM(S['[a],T)", "SUM(S['[a],T[])", 16)]
    [TestCase("SUM(S[Item '#])+ROWS(T)", "SUM(S[Item '#])+ROWS(T[])", 23)]
    [TestCase("SUM(S[5\" T],T)", "SUM(S[5\" T],T[])", 36)]
    [TestCase("LET(T,5,T+1)", "_xlfn.LET(_xlpm.T,5,_xlpm.T+1)", 6)]
    [TestCase("LET(x,T,SUM(x))", "_xlfn.LET(_xlpm.x,T[],SUM(_xlpm.x))", 6)]
    [TestCase("SUM(INDIRECT(\"T\"))", "SUM(INDIRECT(\"T\"))", 6)]
    [TestCase("SUM(INDIRECT(\"T\",FALSE))", "SUM(INDIRECT(\"T\",FALSE))", 6)]
    [TestCase("SUM(Table.1)", "SUM(Table.1[])", 4)]
    [TestCase("SUM(T,Other)", "SUM(T[],Other)", XLError.NameNotRecognized)]
    public void Formula_gets_the_text_of_a_file(string formula, string expectedFormula, object expected)
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula;
        ws.Cell("A2").SetDynamicFormulaA1(formula);
        ws.Cell("A3").FormulaR1C1 = formula.Replace("A3:A9", "R3C1:R9C1");
        ws.Range("A4").FormulaArrayA1 = formula;

        foreach (var cell in ws.Range("A1:A4").Cells())
            Assert.AreEqual(expected, cell.Value, cell.Address.ToString());

        Assert.AreEqual(expectedFormula, ws.Cell("A1").FormulaA1);
        Assert.AreEqual(expectedFormula, ws.Cell("A2").FormulaA1);
        Assert.AreEqual(expectedFormula.Replace("A3:A9", "$A$3:$A$9"), ws.Cell("A3").FormulaA1);
        Assert.AreEqual(expectedFormula, ws.Cell("A4").FormulaA1.Trim('{', '}'));
    }

    [Test]
    public void Expression_can_have_the_name_of_a_table()
    {
        using var wb = CreateWorkbook();

        Assert.AreEqual(6, wb.Evaluate("=SUM(T)"));
        Assert.AreEqual(6, wb.Evaluate("SUM(INDIRECT(\"T\"))"));
        Assert.AreEqual(6, wb.Worksheet(1).Evaluate("SUM(T)"));
        Assert.AreEqual(3, wb.Worksheet(1).EvaluateFormula("=T").Ranges.Single().RowCount());
    }

    [Test]
    public void Defined_name_can_refer_to_a_table()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        ws.DefinedNames.Add("Data", "=T");
        ws.Cell("F1").FormulaA1 = "SUM(Data)";

        Assert.AreEqual("T[]", ws.DefinedNames.Single().RefersTo);
        Assert.AreEqual(6, ws.Cell("F1").Value);
    }

    /// <summary>
    /// A name in a sheet can have the text of a table.
    /// </summary>
    [Test]
    public void Defined_name_of_the_sheet_has_priority()
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet();
        ws.DefinedNames.Add("T", "100");
        ws.Cell("A1").FormulaA1 = "SUM(T)";
        ws.Cell("A2").FormulaA1 = "SUM(INDIRECT(\"T\"))";
        var otherCell = wb.Worksheet(1).Cell("F1");
        otherCell.FormulaA1 = "SUM(T)";

        Assert.AreEqual("SUM(T)", ws.Cell("A1").FormulaA1);
        Assert.AreEqual(100, ws.Cell("A1").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("A2").Value);
        Assert.AreEqual(6, otherCell.Value);
    }

    [Test]
    public void Defined_name_of_the_workbook_has_priority()
    {
        using var wb = CreateWorkbook();
        wb.DefinedNames.Add("T", "100");
        var ws = wb.Worksheet(1);
        ws.Cell("F1").FormulaA1 = "SUM(T)";
        ws.Cell("F2").FormulaA1 = $"T+'{ws.Name}'!E5";
        wb.DefinedNames.Add("Data", "T");

        Assert.AreEqual("SUM(T)", ws.Cell("F1").FormulaA1);
        Assert.AreEqual($"T+'{ws.Name}'!E5", ws.Cell("F2").FormulaA1);
        Assert.AreEqual(100, ws.Cell("F1").Value);
        Assert.AreEqual("T", wb.DefinedName("Data")!.RefersTo);
    }

    // The copy and the load set the formulas before the sheet has the name T. The text T of these formulas is always a name.
    [Test]
    public void Copy_and_load_keep_a_defined_name_with_the_text_of_a_table([Values] bool isLoad)
    {
        using var wb = CreateWorkbook();
        var ws = wb.AddWorksheet("Names");
        ws.DefinedNames.Add("Data", "1");
        ws.DefinedNames.Add("T", "100");
        ws.DefinedName("Data")!.RefersTo = "T";
        ws.Cell("A1").FormulaA1 = "SUM(T)";
        ws.Cell("A2").SetDynamicFormulaA1("SUM(T)");
        ws.Cell("A3").FormulaA1 = "SUM(Data)";
        ws.Range("A4").FormulaArrayA1 = "SUM(T)";
        ws.CopyTo("Copy");

        using var file = PackageEditor.Save(wb);
        using var loaded = isLoad ? new XLWorkbook(file) : null;
        var copy = (loaded ?? wb).Worksheet("Copy");
        copy.Workbook.RecalculateAllFormulas();

        CollectionAssert.AreEqual(new[] { "SUM(T)", "SUM(T)", "SUM(Data)", "SUM(T)" }, copy.Range("A1:A4").Cells().Select(cell => cell.FormulaA1));
        Assert.AreEqual("T", copy.DefinedName("Data")!.RefersTo);
        foreach (var cell in copy.Range("A1:A4").Cells())
            Assert.AreEqual(100, cell.Value, cell.Address.ToString());
    }

    [Test]
    public void Formula_follows_the_table()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        var cell = ws.Cell("F1");
        cell.FormulaA1 = "SUM(T)";
        ws.Cell("F2").FormulaA1 = "FORMULATEXT(F1)";
        ws.Cell("F3").FormulaA1 = "SUM(INDIRECT(\"T\"))";
        Assert.AreEqual(6, cell.Value);
        Assert.AreEqual("=SUM(T)", ws.Cell("F2").Value);
        Assert.AreEqual(6, ws.Cell("F3").Value);

        ws.Cell("A2").Value = 11;
        Assert.AreEqual(16, cell.Value);
        Assert.AreEqual(16, ws.Cell("F3").Value);

        ws.Table("T").Name = "V";

        Assert.AreEqual("SUM(V[])", cell.FormulaA1);
        Assert.AreEqual(16, cell.Value);
        Assert.AreEqual("=SUM(V)", ws.Cell("F2").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("F3").Value);
    }

    [Test]
    public void File_has_the_brackets()
    {
        using var wb = CreateWorkbook();
        wb.Worksheet(1).Cell("F1").FormulaA1 = "SUM(T)";
        using var file = PackageEditor.Save(wb);

        StringAssert.Contains(">SUM(T[])<", PackageEditor.Read(file, "xl/worksheets/sheet1.xml").ToString());
        using var loaded = new XLWorkbook(file);
        Assert.AreEqual(6, loaded.Worksheet(1).Cell("F1").Value);
    }

    /// <summary>
    /// The table <c>T</c> has 1, 2 and 3. The table <c>Table.1</c> has 4. The table <c>S</c> has columns with
    /// special characters.
    /// </summary>
    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("A1").InsertData(new object[] { "A", 1, 2, 3 }).CreateTable("T");
        ws.Cell("C1").InsertData(new object[] { "A", 4 }).CreateTable("Table.1");
        ws.Cell("J1").InsertData(new object[] { ("[a", "Item #", "5\" T"), (10, 20, 30) }).CreateTable("S");
        return wb;
    }
}
