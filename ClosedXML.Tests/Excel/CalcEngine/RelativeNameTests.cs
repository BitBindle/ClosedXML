using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The relative references of a defined name belong to the cell <c>A1</c>. In a formula, they move with the cell.
/// </summary>
[TestFixture]
public class RelativeNameTests
{
    // The workbook l3/oracle.xlsx in the repository DnaCalc/DnaCalc has these names and the results of Excel.
    [TestCase("C3", "LeftCell", "Nm!XFD1", "B3")]
    [TestCase("C4", "AboveCell", "Nm!A1048576", "C3")]
    [TestCase("D4", "ColA", "Nm!$A1", "A4")]
    // No result is recorded for the other names.
    [TestCase("D4", "RowOne", "Nm!A$1", "D1")]
    [TestCase("D4", "Fixed", "Nm!$A$1", "A1")]
    [TestCase("XFD1048576", "NextCell", "Nm!B2", "A1")]
    [Issue("339")]
    public void Relative_reference_moves_with_the_cell(string address, string name, string refersTo, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        ws.Cell(expected).Value = 7;
        wb.DefinedNames.Add(name, refersTo);
        ws.Cell(address).FormulaA1 = name;
        Assert.AreEqual(7, ws.Cell(address).Value);

        // The formula depends on the moved cell.
        ws.Cell(expected).Value = 8;
        Assert.AreEqual(8, ws.Cell(address).Value);
    }

    [TestCase("SUM(Three)", 9d)]
    [TestCase("SUM(Column)", 12d)]
    [TestCase("SUM(Rows)", 12d)]
    [TestCase("Total", 9d)]
    [TestCase("Outer", 10d)]
    [TestCase("AddLeft(100)", 103d)]
    [TestCase("LET(f,AddLeft,f(100))", 103d)]
    [TestCase("SUM(Both)", 18d)]
    [TestCase("ROW(Three)", 3d)]
    [TestCase("SUM(INDIRECT(\"Three\"))", 9d)]
    [TestCase("OFFSET(Left,1,0)", 4d)]
    [Issue("339")]
    public void Name_can_be_a_part_of_a_formula(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Data");
        ws.Cell("D3").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("D3").Value);
        Assert.AreEqual(expected, ws.Evaluate(formula, "D3"));
    }

    [Test]
    [Issue("339")]
    public void Name_can_use_the_same_name_in_a_different_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");
        wb.DefinedNames.Add("Next", "Data!A1048576+1");
        ws.Cell("A1").Value = 1;
        ws.Range("A2:A5").FormulaA1 = "Next";
        Assert.AreEqual(5, ws.Cell("A5").Value);

        ws.Cell("A1").Value = 10;
        Assert.AreEqual(14, ws.Evaluate("A5"));
    }

    [Test]
    [Issue("339")]
    public void Formula_without_a_cell_uses_the_references_of_the_name()
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(3, wb.Worksheet("Data").Evaluate("SUM(Three)"));
    }

    [Test]
    [Issue("339")]
    public void Array_formula_uses_its_first_cell()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Data");
        ws.Range("E2:E4").FormulaArrayA1 = "Column*1";
        Assert.AreEqual(2, ws.Cell("E2").Value);
        Assert.AreEqual(3, ws.Cell("E3").Value);
        Assert.AreEqual(4, ws.Cell("E4").Value);
    }

    [Test]
    [Issue("339")]
    public void Reference_to_sheets_moves_with_the_cell()
    {
        using var wb = CreateWorkbook();
        wb.AddWorksheet("Second").Cell("B3").Value = 100;
        wb.DefinedNames.Add("Sheets", "Data:Second!A1");
        wb.AddWorksheet("Result").Cell("B3").FormulaA1 = "SUM(Sheets)";
        Assert.AreEqual(103, wb.Worksheet("Result").Cell("B3").Value);
    }

    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Data");

        // Each cell of the first three columns has the number of its row.
        for (var row = 1; row <= 6; ++row)
            ws.Range(row, 1, row, 3).Value = row;

        // For the cell D3, the name Left is C3, and the name Three is A3:C3.
        wb.DefinedNames.Add("Left", "Data!XFD1");
        wb.DefinedNames.Add("Three", "Data!$A1:$C1");
        wb.DefinedNames.Add("Column", "Data!$A1:$A3");
        wb.DefinedNames.Add("Rows", "Data!$A$1:$C$1,Data!$A1:$C1");
        wb.DefinedNames.Add("Total", "SUM(Data!$A1:$C1)");
        ws.DefinedNames.Add("Outer", "Total+1");
        wb.DefinedNames.Add("AddLeft", "LAMBDA(x,x+Data!XFD1)");
        wb.DefinedNames.Add("Both", "Data!$A$1:$C1");
        return wb;
    }
}
