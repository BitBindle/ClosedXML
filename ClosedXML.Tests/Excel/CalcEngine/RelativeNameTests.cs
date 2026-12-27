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
    // The rule for the edge of the sheet is in the sources of the same repository.
    [TestCase("A1", "LeftCell", "Nm!XFD1", "XFD1")]
    // No result is recorded for the other names. The workbook has INDIRECT("LeftCell") only as the formula of a cell.
    [TestCase("E3", "Text", "INDIRECT(\"LeftCell\")", "D3")]
    [TestCase("D4", "RowOne", "Nm!A$1", "D1")]
    [TestCase("D4", "Fixed", "Nm!$A$1", "A1")]
    [TestCase("XFD1048576", "NextCell", "Nm!B2", "A1")]
    [Issue("468")]
    public void Relative_reference_moves_with_the_cell(string address, string name, string refersTo, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        ws.Cell(expected).Value = 7;
        wb.DefinedNames.Add(name, refersTo);
        if (name != "LeftCell")
            wb.DefinedNames.Add("LeftCell", "Nm!XFD1");
        ws.Cell(address).FormulaA1 = name;
        Assert.AreEqual(7, ws.Cell(address).Value);

        // The formula depends on the moved cell.
        ws.Cell(expected).Value = 8;
        Assert.AreEqual(8, ws.Cell(address).Value);
    }

    // The names and the results of Excel are from DnaCalc/DnaCalc. The steps are an insert of row 1, an insert of column A and a
    // delete of row 2. Excel writes the sheet before the error, e.g. Nm!#REF!, and ClosedXML writes only the error.
    [TestCase("Nm!$A$1:$A3", "Nm!$A$2:$A3", "Nm!$B$2:$B3", "#REF!")]
    [TestCase("Nm!$A1:$A$3", "Nm!$A1:$A$4", "Nm!$B1:$B$4", "Nm!$B1:$B$3")]
    [TestCase("Nm!$A$1:B$1", "Nm!$A$2:B$2", "Nm!$B$2:B$2", "#REF!")]
    [TestCase("Nm!A$1:$B$1", "Nm!A$2:$B$2", "Nm!A$2:$C$2", "#REF!")]
    // The recording has these names, but a different order of the steps. For Nm!$A$1, it has no delete of the row of the name.
    [TestCase("Nm!XFD1", "Nm!XFD1", "Nm!XFD1", "Nm!XFD1")]
    [TestCase("Nm!A1048576", "Nm!A1048576", "Nm!A1048576", "Nm!A1048576")]
    [TestCase("Nm!$A1", "Nm!$A1", "Nm!$B1", "Nm!$B1")]
    [TestCase("Nm!$A$1", "Nm!$A$2", "Nm!$B$2", "#REF!")]
    // These results are not recorded.
    [TestCase("Other!$A$1+Nm!$A$1", "Other!$A$1+Nm!$A$2", "Other!$A$1+Nm!$B$2", "Other!$A$1+#REF!")]
    [TestCase("SUM(Nm!$1:3)", "SUM(Nm!$2:3)", "SUM(Nm!$2:3)", "SUM(#REF!)")]
    [TestCase("SUM(Nm!$A:C)", "SUM(Nm!$A:C)", "SUM(Nm!$B:C)", "SUM(Nm!$B:C)")]
    [TestCase("SUM(Nm!$A$1:$A3)+Nm!$A$1", "SUM(Nm!$A$2:$A3)+Nm!$A$2", "SUM(Nm!$B$2:$B3)+Nm!$B$2", "SUM(#REF!)+#REF!")]
    [TestCase("SUM(Nm!A1:$XFD$1048576)", "SUM(#REF!)", "SUM(#REF!)", "SUM(#REF!)")]
    [TestCase("SUM(Nm!$A$1#)", "SUM(Nm!$A$2#)", "SUM(Nm!$B$2#)", "SUM(#REF!)")]
    [Issue("468")]
    public void Insert_and_delete_move_only_absolute_positions_of_a_name(string refersTo, string afterRow, string afterColumn, string afterDelete)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        wb.AddWorksheet("Other");
        var name = wb.DefinedNames.Add("Name", refersTo);

        ws.Row(1).InsertRowsAbove(1);
        Assert.AreEqual(afterRow, name.RefersTo);

        ws.Column(1).InsertColumnsBefore(1);
        Assert.AreEqual(afterColumn, name.RefersTo);

        ws.Row(2).Delete();
        Assert.AreEqual(afterDelete, name.RefersTo);
    }

    [TestCase("Nm!A$1:$C1", 1, "Nm!A$1:$B1")]
    [TestCase("Nm!$A1:C$1", 2, "Nm!$A1:C$1")]
    [TestCase("Nm!$C1", 3, "#REF!")]
    [TestCase("Nm!C1", 3, "Nm!C1")]
    [Issue("468")]
    public void Delete_of_a_column_moves_only_absolute_positions_of_a_name(string refersTo, int column, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        var name = wb.DefinedNames.Add("Name", refersTo);
        ws.Column(column).Delete();
        Assert.AreEqual(expected, name.RefersTo);
    }

    [TestCase("Nm!$B$2", "Nm!$B$3", "Nm!$C$3")]
    [TestCase("Nm!$B2", "Nm!$B2", "Nm!$B2")]
    [TestCase("Nm!B$2", "Nm!B$2", "Nm!B$2")]
    [Issue("468")]
    public void Insert_of_cells_moves_only_an_absolute_reference_of_a_name(string refersTo, string afterDown, string afterRight)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        var name = wb.DefinedNames.Add("Name", refersTo);
        ws.Range("A1:C1").InsertRowsAbove(1);
        Assert.AreEqual(afterDown, name.RefersTo);

        ws.Range("A1:A5").InsertColumnsBefore(1);
        Assert.AreEqual(afterRight, name.RefersTo);

        ws.Range("A1:A5").Delete(XLShiftDeletedCells.ShiftCellsLeft);
        ws.Range("A1:C1").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.AreEqual(refersTo, name.RefersTo);
    }

    [Test]
    [Issue("468")]
    public void Absolute_position_before_an_insert_does_not_move()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        var name = wb.DefinedNames.Add("Name", "Nm!$A$1:$A3");
        ws.Row(2).InsertRowsAbove(1);
        Assert.AreEqual("Nm!$A$1:$A3", name.RefersTo);
        ws.Row(2).Delete();
        Assert.AreEqual("Nm!$A$1:$A3", name.RefersTo);
    }

    [Test]
    [Issue("468")]
    public void Formula_with_a_name_has_the_same_result_after_an_insert()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Nm");
        wb.DefinedNames.Add("ColA", "Nm!$A1");
        ws.Cell("A4").Value = 6;
        ws.Cell("A5").Value = 9;
        ws.Cell("D4").FormulaA1 = "ColA";
        Assert.AreEqual(6, ws.Cell("D4").Value);

        ws.Row(1).InsertRowsAbove(1);
        Assert.AreEqual(6, ws.Evaluate("D5"));
    }

    [TestCase("SUM(Three)", 9d)]
    [TestCase("SUM(Column)", 12d)]
    [TestCase("SUM(Rows)", 12d)]
    [TestCase("SUM(FullRow)", 6d)]
    [TestCase("SUM(FullColumn)", 21d)]
    [TestCase("Total", 9d)]
    [TestCase("Outer", 10d)]
    [TestCase("AddLeft(100)", 103d)]
    [TestCase("LET(f,AddLeft,f(100))", 103d)]
    [TestCase("SUM(Both)", 18d)]
    [TestCase("ROW(Three)", 3d)]
    [TestCase("SUM(INDIRECT(\"Three\"))", 9d)]
    [TestCase("OFFSET(Left,1,0)", 4d)]
    [Issue("468")]
    public void Name_can_be_a_part_of_a_formula(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Data");
        ws.Cell("D3").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Cell("D3").Value);
        Assert.AreEqual(expected, ws.Evaluate(formula, "D3"));
    }

    [Test]
    [Issue("468")]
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
    [Issue("468")]
    public void Formula_without_a_cell_uses_the_references_of_the_name()
    {
        using var wb = CreateWorkbook();
        Assert.AreEqual(3, wb.Worksheet("Data").Evaluate("SUM(Three)"));
    }

    [Test]
    [Issue("468")]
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
    [Issue("468")]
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
        wb.DefinedNames.Add("FullRow", "Data!1048576:1048576");
        wb.DefinedNames.Add("FullColumn", "Data!XFD:XFD");
        wb.DefinedNames.Add("Total", "SUM(Data!$A1:$C1)");
        ws.DefinedNames.Add("Outer", "Total+1");
        wb.DefinedNames.Add("AddLeft", "LAMBDA(x,x+Data!XFD1)");
        wb.DefinedNames.Add("Both", "Data!$A$1:$C1");
        return wb;
    }
}
