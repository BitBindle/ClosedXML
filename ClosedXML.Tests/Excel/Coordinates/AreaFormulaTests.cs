using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;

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
    [Issue("221")]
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
        yield return new("A3:A10", "$B3>B1", ws => ws.Rows(2, 4).Delete(), "A4:A7 $B4>B2 | A2:A2 $B2>#REF! | A3:A3 $B3>#REF!");
        yield return new("A3:A10", "$B3>B3", ws => ws.Rows(2, 4).Delete(), "A2:A7 $B2>B2");
        yield return new("A1:E1", "A$2>5", ws => ws.Column(1).Delete(), "A1:D1 A$2>5");
        yield return new("A1:A3 C5:C6", "B1>5", ws => ws.Rows(1, 3).Delete(), "C2:C3 D2>5");
        yield return new("A1:A3", "B1>5", ws => ws.Range("A1:A1").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A2 B2>5");

        // A split can put another area first. The formula stays with the area of the old first cell.
        yield return new("A1:C3", "A1>5", ws => ws.Range("A1:A1").InsertRowsAbove(2), "A3:A5 B1:C3 A3>5");
        yield return new("C3:E5", "C3>5", ws => ws.Range("C3:C3").InsertColumnsBefore(2), "E3:G3 C4:E5 E3>5");
        yield return new("A1:C3", "A1>5", ws => ws.Range("B1:B3").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A3 C1:C3 A1>5");
        yield return new("A1:B3", "A1>5", ws => ws.Range("A1:A3").Delete(XLShiftDeletedCells.ShiftCellsUp), "B1:B3 B1>5");

        // The shift moves only some cells. Two rules are necessary when the moved cells need a different formula.
        yield return new("A5:F20", "$H5>5", ws => ws.Range("A5:C5").InsertRowsAbove(2), "A7:C22 $H5>5 | D5:F20 $H5>5");
        yield return new("A1:C3", "$E1>5", ws => ws.Range("A1:A1").InsertRowsAbove(1), "A2:A4 $E1>5 | B1:C3 $E1>5");
        yield return new("A1:C3", "$E1>5", ws => ws.Range("B1:B1").InsertRowsAbove(1), "A1:A3 C1:C3 $E1>5 | B2:B4 $E1>5");
        yield return new("A1:C3", "$E1>5", ws => ws.Range("A1:A1").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A2 $E2>5 | B1:C3 $E1>5");
        yield return new("A1:C3", "A$5>5", ws => ws.Range("A1:A1").InsertColumnsBefore(1), "B1:D1 A$5>5 | A2:C3 A$5>5");
        yield return new("A1:C3", "A$5>5", ws => ws.Range("A1:A1").Delete(XLShiftDeletedCells.ShiftCellsLeft), "A1:B1 B$5>5 | A2:C3 A$5>5");
        yield return new("A1:C1048576", "$E1>5", ws => ws.Range("A1:A1").InsertRowsAbove(1), "A2:A1048576 $E1>5 | B1:C1048576 $E1>5");
        yield return new("A1:C1048576", "$E1>5", ws => ws.Range("A1:A1").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A1048576 $E2>5 | B1:C1048576 $E1>5");
        yield return new("A1:XFD3", "A$5>5", ws => ws.Range("A1:A1").InsertColumnsBefore(1), "B1:XFD1 A$5>5 | A2:XFD3 A$5>5");
        yield return new("A1:C1048576", "A1>5", ws => ws.Range("A1:A1").InsertRowsAbove(1), "A1:C1048576 A1>5");

        // The delete removes all cells of the area with the first cell.
        yield return new("A1:B2 D1:E2", "$G1>5", ws => ws.Range("A1:D2").Delete(XLShiftDeletedCells.ShiftCellsUp), "E1:E2 $G1>5");
        yield return new("A1:B2 D1:E4", "$G1>5", ws => ws.Range("A1:D2").Delete(XLShiftDeletedCells.ShiftCellsUp), "D1:D2 $G3>5 | E1:E4 $G1>5");

        // The shift does not change the reference, but the cells that move need a different relative reference.
        foreach (var sheet in new[] { "Other!", "Other:Last!", "[1]Other!", "[1]Other:Last!", "!" })
            yield return new("A5:F20", $"{sheet}H5>5", ws => ws.Range("A5:C5").InsertRowsAbove(2), $"A7:C22 {sheet}H5>5 | D5:F20 {sheet}K5>5");

        // The formula has no relative reference, so all cells keep one rule.
        yield return new("A1:C3 E1:E3", "$H$1>5", ws => ws.Range("A1:A1").InsertRowsAbove(1), "A2:A4 B1:C3 E1:E3 $H$1>5");

        // The shift moves the referenced cells of only one area.
        yield return new("A1:A3 A10:A12", "$H1>5", ws => ws.Range("H5:H5").InsertRowsAbove(2), "A1:A3 $H1>5 | A10:A12 $H12>5");

        // Full rows move the cells and the references. Only the first row of an area uses a row that stays.
        yield return new("C2:C5 A20:A25", "C1>5", ws => ws.Row(20).InsertRowsAbove(1), "C2:C5 A22:A26 C1>5 | A21:A21 A19>5");
        yield return new("A2:A5 A20:A25", "A1>5", ws => ws.Row(2).InsertRowsAbove(1), "A3:A3 A1>5 | A4:A6 A21:A26 A3>5");

        // Only the last row of the second area uses a row that moves.
        yield return new("C6:C10 A20:A25", "C1>5", ws => ws.Row(20).InsertRowsAbove(1), "C6:C10 A26:A26 C1>5 | A21:A25 A15>5");
        yield return new("F3:J3 T1:Y1", "A3>5", ws => ws.Column(20).InsertColumnsBefore(1), "F3:J3 Z1:Z1 A3>5 | U1:Y1 O1>5");

        // Only the first row or the first column of the second area needs another relative reference.
        yield return new("C2:C5 A20:A25", "C1>5", ws => ws.Rows(18, 20).Delete(), "C2:C5 A19:A22 C1>5 | A18:A18 #REF!>5");
        yield return new("C2:C5 A20:A21", "C1>5", ws => ws.Row(20).InsertRowsAbove(1), "C2:C5 A22:A22 C1>5 | A21:A21 A19>5");
        yield return new("B3:E3 T1:Y1", "A3>5", ws => ws.Column(20).InsertColumnsBefore(1), "B3:E3 V1:Z1 A3>5 | U1:U1 S1>5");

        // For the second area, the reference continues at the other side of the sheet.
        yield return new("C2:C5 A2:A5", "A2>5", ws => ws.Range("C2:C2").InsertRowsAbove(1), "C3:C6 A2>5 | A2:A5 XFC2>5");

        // The cells that move keep the references to cells that stay. Excel 16 gives this result for the first rule.
        yield return new("A4:C13", "$H4>5", ws => ws.Range("A8:C8").InsertRowsAbove(1), "A4:C8 $H4>5 | A9:C14 $H8>5");
        yield return new("A4:C13", "$H4>5", ws => ws.Range("A8:C9").Delete(XLShiftDeletedCells.ShiftCellsUp), "A4:C7 $H4>5 | A8:C11 $H10>5");
        yield return new("D1:M3", "D$8>5", ws => ws.Range("H1:H3").InsertColumnsBefore(1), "D1:H3 D$8>5 | I1:N3 H$8>5");
        yield return new("A4:C13", "Other!A4>5", ws => ws.Row(8).InsertRowsAbove(1), "A4:C8 Other!A4>5 | A9:C14 Other!A8>5");
        yield return new("A4:F13", "$H4>5", ws => ws.Range("B8:C8").InsertRowsAbove(1), "A4:A13 D4:F13 B4:C8 $H4>5 | B9:C14 $H8>5");
        yield return new("A1:A1048576", "Other!B1>5", ws => ws.Row(5).InsertRowsAbove(1), "A1:A5 Other!B1>5 | A6:A1048576 Other!B5>5");

        // Excel also makes a new rule for the cell that does not have the cell above it with it.
        yield return new("A2:A10", "A2>A1", ws => ws.Row(5).InsertRowsAbove(1), "A2:A5 A7:A11 A2>A1 | A6:A6 A6>A4");
        yield return new("A2:A10", "A2>A1", ws => ws.Row(10).InsertRowsAbove(1), "A2:A10 A2>A1 | A11:A11 A11>A9");
        yield return new("B1:K1", "B1>A1", ws => ws.Column(11).InsertColumnsBefore(1), "B1:K1 B1>A1 | L1:L1 L1>J1");
        yield return new("A3:A13", "A3>A2+A1", ws => ws.Row(9).Delete(), "A3:A8 A11:A12 A3>A2+A1 | A9:A9 A9>#REF!+A8 | A10:A10 A10>A9+#REF!");
        yield return new("C1:M1", "C1>B1+A1", ws => ws.Column(9).Delete(), "C1:H1 K1:L1 C1>B1+A1 | I1:I1 I1>#REF!+H1 | J1:J1 J1>I1+#REF!");
        yield return new("A6:A17", "A6>AVERAGE(A1:A5)", ws => ws.Row(6).InsertRowsAbove(1), "A7:A7 A7>AVERAGE(A1:A5) | A8:A11 A8>AVERAGE(A2:A7) | A12:A18 A12>AVERAGE(A7:A11)");
        yield return new("A6:A30", "A6>AVERAGE(A1:A5)", ws => ws.Row(15).InsertRowsAbove(1), "A6:A15 A21:A31 A6>AVERAGE(A1:A5) | A16:A16 A16>AVERAGE(A10:A14) | A17:A20 A17>AVERAGE(A11:A16)");

        // The delete removes the cells that most cells of the rule use.
        yield return new("G1:G6", "G1>F1", ws => ws.Range("E3:F10").Delete(XLShiftDeletedCells.ShiftCellsLeft), "G1:G2 G1>F1 | E3:E6 E3>#REF!");
        yield return new("A7:F7", "A7>A6", ws => ws.Range("C5:H6").Delete(XLShiftDeletedCells.ShiftCellsUp), "A7:B7 A7>A6 | C5:F5 C5>#REF!");

        // The same is true for a rule that uses the cell below it.
        yield return new("A1:A10", "A1<>A2", ws => ws.Row(5).InsertRowsAbove(1), "A1:A3 A6:A11 A1<>A2 | A4:A5 A4<>A6");
        yield return new("A1:A10", "A1<>A2", ws => ws.Row(5).Delete(), "A1:A3 A5:A9 A1<>A2 | A4:A4 A4<>#REF!");
        yield return new("A1:J1", "A1<>B1", ws => ws.Column(5).InsertColumnsBefore(1), "A1:C1 F1:K1 A1<>B1 | D1:E1 D1<>F1");
        yield return new("A1:J1", "A1<>B1", ws => ws.Column(5).Delete(), "A1:C1 E1:I1 A1<>B1 | D1:D1 D1<>#REF!");

        // A part of a full column or a full row stays at the edge of the sheet.
        yield return new("A1:A1048576", "Other!B1>5", ws => ws.Row(5).Delete(), "A1:A4 Other!B1>5 | A5:A1048576 Other!B6>5");
        yield return new("A1:XFD1", "Other!A2>5", ws => ws.Column(5).Delete(), "A1:D1 Other!A2>5 | E1:XFD1 Other!F2>5");
        yield return new("A1:B1048576", "$H1>5", ws => ws.Range("B5:B7").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:A1048576 B1:B4 $H1>5 | B5:B1048576 $H8>5");
        yield return new("A6:A1048576", "Other!B1>5", ws => ws.Row(8).Delete(), "A6:A7 Other!B1>5 | A8:A1048575 Other!B4>5");

        // The delete removes the start or the end of the range for some cells. Each of these cells gets its own rule.
        yield return new("C10:C20", "SUM(A1:A3)>5", ws => ws.Range("A5:C6").Delete(XLShiftDeletedCells.ShiftCellsUp), "C8:C9 SUM(A1:A3)>5 | C10:C10 SUM(A3:A4)>5 | C11:C12 SUM(A4)>5 | C13:C13 SUM(A5:A6)>5 | C14:C18 SUM(A5:A7)>5");
        yield return new("J3:T3", "SUM(A1:C1)>5", ws => ws.Range("E1:F3").Delete(XLShiftDeletedCells.ShiftCellsLeft), "H3:I3 SUM(A1:C1)>5 | J3:J3 SUM(C1:D1)>5 | K3:L3 SUM(D1)>5 | M3:M3 SUM(E1:F1)>5 | N3:R3 SUM(E1:G1)>5");
        yield return new("C10:C20", "SUM(A$1:A9)>5", ws => ws.Range("A12:B13").Delete(XLShiftDeletedCells.ShiftCellsUp), "C10:C12 SUM(A$1:A9)>5 | C13:C13 SUM(A$1:A11)>5 | C14:C20 SUM(A$1:A11)>5");
        yield return new("C10:C20", "SUM(A3:A1)>5", ws => ws.Range("A5:C6").Delete(XLShiftDeletedCells.ShiftCellsUp), "C8:C9 SUM(A3:A1)>5 | C10:C10 SUM(A4:A3)>5 | C11:C12 SUM(A4)>5 | C13:C13 SUM(A6:A5)>5 | C14:C18 SUM(A7:A5)>5");

        // More than 100 cells need their own formula. They use the formula of the first one.
        yield return new("C201:C500", "SUM(A1:A200)>5", ws => ws.Range("A101:C201").Delete(XLShiftDeletedCells.ShiftCellsUp), "C101:C300 SUM(A2:A100)>5 | C301:C399 SUM(A101:A300)>5");

        // Many cells of the rule use the inserted or the deleted cells.
        yield return new("A3:A12", "A3>A2+A1", ws => ws.Row(9).Delete(), "A3:A8 A11:A11 A3>A2+A1 | A9:A9 A9>#REF!+A8 | A10:A10 A10>A9+#REF!");
        yield return new("A6:A17", "A6>AVERAGE(A1:A5)", ws => ws.Row(10).InsertRowsAbove(1), "A6:A10 A16:A18 A6>AVERAGE(A1:A5) | A11:A11 A11>AVERAGE(A5:A9) | A12:A15 A12>AVERAGE(A6:A11)");
        yield return new("F1:Q1", "F1>AVERAGE(A1:E1)", ws => ws.Column(10).InsertColumnsBefore(1), "F1:J1 P1:R1 F1>AVERAGE(A1:E1) | K1:K1 K1>AVERAGE(E1:I1) | L1:O1 L1>AVERAGE(F1:K1)");
        yield return new("A1:A10", "C4>5", ws => ws.Row(5).InsertRowsAbove(1), "A1:A1 A6:A11 C4>5 | A2:A5 C6>5");
        yield return new("A1:B10", "C1>5", ws => ws.Range("C3:C3").InsertRowsAbove(1), "A1:B2 B3:B10 C1>5 | A3:A10 C4>5");
        yield return new("A2:A10", "A2>A1", ws => ws.Row(2).InsertRowsAbove(1), "A3:A3 A3>A1 | A4:A11 A4>A3");
        yield return new("A2:A10", "A2>A1", ws => ws.Row(2).Delete(), "A2:A2 A2>#REF! | A3:A9 A3>A2");
        yield return new("A1:B2 D1:E4", "$H1>5", ws => ws.Range("A1:B1").Delete(XLShiftDeletedCells.ShiftCellsUp), "A1:B1 $H2>5 | D1:E4 $H1>5");

        // An insert in the middle of a block gives different references to the cells at its edge.
        yield return new("A4:E13", "B4>A3", ws => ws.Range("B4:D4").InsertRowsAbove(1), "A4:A13 B5>A3 | E4:E13 B6:C14 F4>E3 | B5:C5 C5>B3 | D5:D5 E4>D3 | D6:D14 E5>D5");
        yield return new("D1:M5", "D2>C1", ws => ws.Range("D2:D4").InsertColumnsBefore(1), "D1:M1 E2>C1 | D5:M5 F2:N3 D6>C5 | E2:E3 E3>C2 | E4:E4 D5>C4 | F4:N4 E5>E4");

        // The delete removes the first cell of the rule. The formula comes from a cell that stays.
        yield return new("C9:F14", "J8>$K11", ws => ws.Range("C4:D9").Delete(XLShiftDeletedCells.ShiftCellsLeft), "C9:D9 C11:F14 J8>$K11 | C10:F10 H9>$K12");

        // A reference to the last row or the last column can leave the sheet. This is no reason for a new rule.
        yield return new("B1:B10 A1:A10", "A1>5", ws => ws.Column(5).InsertColumnsBefore(1), "B1:B10 A1:A10 A1>5");
        yield return new("A2:A10 A1:A1", "A1>5", ws => ws.Row(5).InsertRowsAbove(1), "A2:A5 A7:A11 A1:A1 A1>5 | A6:A6 A4>5");

        yield return new("A1:A10", "A1048576>5", ws => ws.Row(5).InsertRowsAbove(1), "A1:A5 A7:A11 A1048576>5 | A6:A6 A4>5");
        yield return new("A1:A1048576", "A1=A1048576", ws => ws.Row(5).InsertRowsAbove(1), "A1:A5 A7:A1048576 A1=A1048576 | A6:A6 A6=A4");
        yield return new("A1:C1", "XFD1>5", ws => ws.Column(2).InsertColumnsBefore(1), "D1:D1 A1:B1 C1>5 | C1:C1 A1>5");

        yield return new("A2:A10", "$A2>5", ws => ws.Range("A5:A5").InsertRowsAbove(1), "A2:A11 $A2>5");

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

    [Test]
    public void Formulas_of_a_data_validation_without_areas_change_with_another_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet");
        var data = wb.AddWorksheet("Data");
        var validation = ws.Range("A1:A3").CreateDataValidation();
        validation.List(data.Range("A2:A9"));
        validation.ClearRanges();

        data.Row(1).InsertRowsAbove(3);
        validation.AddRange(ws.Range("C1:C3"));

        Assert.AreEqual("C1:C3 Data!$A$5:$A$12", GetDataValidations(ws));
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

        var expected = "A100001:A100001 " + formula.Replace("A9", "A100009");
        Assert.AreEqual(expected, GetDataValidations(ws));

        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using var loaded = new XLWorkbook(ms);
        var loadedSheet = loaded.Worksheets.Single();
        Assert.AreEqual(expected, GetDataValidations(loadedSheet));

        loadedSheet.Cell("A100001").CopyTo("C100001");
        Assert.AreEqual(expected + " | C100001:C100001 " + formula.Replace("A9", "C100009"), GetDataValidations(loadedSheet));
    }

    [Test]
    public void Loaded_extension_formula_can_be_longer_than_the_limit_of_a_new_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        wb.AddWorksheet("Other");
        var formula = "LEN(\"" + new string('x', 200) + "\")+A9+A9+A9+A9+A9+A9+A9+A9+A9+A9+A9";
        ws.Cell("A1").CreateDataValidation().WholeNumber.Between("Other!$A$1", formula);
        ws.Row(1).InsertRowsAbove(100000);
        var expected = ws.DataValidations.Single().MaxValue;
        Assert.That(expected.Length, Is.GreaterThan(255));

        using var ms = new MemoryStream();
        wb.SaveAs(ms, validate: true);
        using (var document = SpreadsheetDocument.Open(ms, false))
            Assert.AreEqual(1, document.WorkbookPart!.WorksheetParts.Sum(part => part.Worksheet!.Descendants<X14.DataValidation>().Count()));

        using var loaded = new XLWorkbook(ms);
        Assert.AreEqual(expected, loaded.Worksheet(1).DataValidations.Single().MaxValue);
    }

    [TestCase(true)]
    [TestCase(false)]
    public void Split_rules_keep_their_settings_and_their_order(bool consolidate)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            AddConditionalFormat(ws, "A1:C3", "$E1>1");
            AddConditionalFormat(ws, "A1:C3", "$E1>2");
            ws.Range("A1:C3").AddConditionalFormat().DataBar(XLColor.Blue).LowestValue().HighestValue();
            AddConditionalFormat(ws, "A1:C3", "$E1>3");
            ws.ConditionalFormats.First().SetStopIfTrue();
            var validation = ws.Range("A1:C3").CreateDataValidation();
            validation.WholeNumber.Between("$E1", "$F1");
            validation.ErrorMessage = "Text";
            wb.SaveAs(ms, validate: true);
        }

        // The file gives a priority to each rule.
        using (var wb = new XLWorkbook(ms))
        {
            wb.Worksheets.Single().Range("A1:A1").InsertRowsAbove(1);
            wb.SaveAs(ms, new SaveOptions { ConsolidateConditionalFormatRanges = consolidate, ConsolidateDataValidationRanges = consolidate, ValidatePackage = true });
        }

        using (var document = SpreadsheetDocument.Open(ms, false))
        {
            var rules = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<ConditionalFormattingRule>().ToList();
            CollectionAssert.AreEquivalent(Enumerable.Range(1, 7), rules.Select(rule => rule.Priority!.Value));
        }

        using var loaded = new XLWorkbook(ms);
        var sheet = (XLWorksheet)loaded.Worksheets.Single();
        var formats = sheet.ConditionalFormats.ToList<XLConditionalFormat>();
        CollectionAssert.AreEqual(
            new[] { "$E1>1", "$E1>1", "$E1>2", "$E1>2", "DataBar", "$E1>3", "$E1>3" },
            formats.Select(cf => cf.ConditionalFormatType == XLConditionalFormatType.DataBar ? "DataBar" : cf.Values[1]!.Value));
        CollectionAssert.AreEqual(new[] { true, true, false, false, false, false, false }, formats.Select(cf => cf.StopIfTrue));
        Assert.AreEqual("A2:A4", formats[0].Areas.ToSpaceList());
        Assert.AreEqual("B1:C3", formats[1].Areas.ToSpaceList());
        Assert.AreEqual(XLColor.Red, formats[1].Style.Fill.BackgroundColor);
        CollectionAssert.AreEquivalent(
            new[] { "A2:A4 $E1 $F1 Text", "B1:C3 $E1 $F1 Text" },
            sheet.DataValidations.Select<XLDataValidation, string>(dv => $"{dv.Areas.ToSpaceList()} {dv.MinValue} {dv.MaxValue} {dv.ErrorMessage}"));
    }

    [Test]
    public void Invalid_loaded_formula_does_not_stop_a_shift_of_some_cells()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        AddConditionalFormat(ws, "A1:C3", "B1>5");
        ws.ConditionalFormats.Single<XLConditionalFormat>().Values[1] = new XLFormula("B1>(") { IsFormula = true };

        ws.Range("A1:A1").InsertRowsAbove(1);

        Assert.AreEqual("A2:A4 B1:C3 B1>(", GetConditionalFormats(ws));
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

        CollectionAssert.AreEqual(new[] { "A1:A1 B1>5", "A2:A2 B1>5", "D1:D2 F1>5", "G5:G6 G1:G2 $B$1>5" }, SaveAndReadDataValidations(wb));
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
            Assert.AreEqual("D5:D6 A1:A3 E5>5 | H5:H6 H1:H1 Other!B5:B7", GetDataValidations(wb.Worksheet(1)));
            wb.SaveAs(ms, new SaveOptions { ConsolidateDataValidationRanges = consolidate, ValidatePackage = true });
        }

        CollectionAssert.AreEqual(new[] { "D5:D6 A1:A3 E5>5" }, ReadDataValidations(ms));
    }

    [TestCase("A1:A4 A6:A10", "B1>5", "A1:A4 A6:A10 B1>5")]
    [TestCase("C1:C10 A1:A10", "D1>5", "C1:C10 A1:A10 D1>5")]
    [TestCase("C1:C5 C6:C10 A1:A10", "D1>5", "C1:C10 A1:A10 D1>5")]
    [TestCase("A3:A4 A1:A2", "B3>5", "A1:A4 B1>5")]
    // For the cell A1, the reference is at the other side of the sheet. The file must keep the formula.
    [TestCase("C1:C10 A1:A10", "A1>5", "C1:C10 A1:A10 A1>5")]
    [TestCase("B1:B10 A1:A10", "A1>5", "B1:B10 A1:A10 A1>5")]
    // An area contains the first cell of the rule.
    [TestCase("B2:B3 A1:C4", "D2>5", "A1:C4 C1>5")]
    [TestCase("B2:B3 A1:C4", "A1>5", "B2:B3 A1:C1 A4:C4 A2:A3 C2:C3 A1>5")]
    public void Load_and_save_keep_the_formula_of_each_area(string areas, string formula, string expected)
    {
        // A data validation with a range of a different sheet goes to the extension list.
        foreach (var isExtension in new[] { false, true })
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                wb.AddWorksheet("Other");
                ws.Cell("A1").CreateDataValidation().WholeNumber.Between(isExtension ? "Other!$A$1" : "0", formula);
                wb.SaveAs(ms, validate: true);
            }

            using (var document = SpreadsheetDocument.Open(ms, true))
            {
                foreach (var part in document.WorkbookPart!.WorksheetParts)
                {
                    foreach (var validation in part.Worksheet!.Descendants<DataValidation>())
                        validation.SequenceOfReferences!.InnerText = areas;

                    foreach (var validation in part.Worksheet!.Descendants<X14.DataValidation>())
                        validation.ReferenceSequence!.Text = areas;
                }
            }

            using (var wb = new XLWorkbook(ms))
                wb.SaveAs(ms, validate: true);

            using (var document = SpreadsheetDocument.Open(ms, false))
            {
                var validations = document.WorkbookPart!.WorksheetParts.SelectMany(part => isExtension
                    ? part.Worksheet!.Descendants<X14.DataValidation>().Select(dv => $"{dv.ReferenceSequence!.Text} {dv.DataValidationForumla2!.InnerText}")
                    : part.Worksheet!.Descendants<DataValidation>().Select(dv => $"{dv.SequenceOfReferences!.InnerText} {dv.Formula2!.Text}")).ToList();
                CollectionAssert.AreEqual(new[] { expected }, validations);
            }
        }
    }

    [TestCase("C1:C10 A1:A10", "A1>5", "C1:C10 A1:A10 A1>5")]
    [TestCase("C1:C10 A1:A10", "D1>5", "C1:C10 A1:A10 D1>5")]
    [TestCase("A3:A4 A1:A2", "B3>5", "A1:A4 B1>5")]
    public void Consolidation_of_a_conditional_format_keeps_the_references(string areas, string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddConditionalFormat(ws, areas, formula);
        using var ms = new MemoryStream();
        wb.SaveAs(ms, new SaveOptions { ConsolidateConditionalFormatRanges = true, ValidatePackage = true });

        using var loaded = new XLWorkbook(ms);

        Assert.AreEqual(expected, GetConditionalFormats(loaded.Worksheets.Single()));
    }

    [Test]
    public void Consolidation_of_equal_conditional_formats_writes_each_area_once()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();

        // For the cell A1, the reference is at the other side of the sheet, so the areas can't become A1:B10.
        AddConditionalFormat(ws, "B1:B10 A1:A10", "A1>5");
        AddConditionalFormat(ws, "B1:B10 A1:A10", "A1>5");
        using var ms = new MemoryStream();
        wb.SaveAs(ms, new SaveOptions { ConsolidateConditionalFormatRanges = true, ValidatePackage = true });

        using var loaded = new XLWorkbook(ms);

        Assert.AreEqual("B1:B10 A1:A10 A1>5", GetConditionalFormats(loaded.Worksheets.Single()));
    }

    [Test]
    public void Save_keeps_the_cells_of_a_data_validation_that_is_equal_to_one_without_areas(
        [Values] bool isEmptyFirst, [Values] bool clearRanges, [Values] bool consolidate)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        foreach (var areas in new[] { "A1:A3", "C1:C3" })
            ws.Range(areas).CreateDataValidation().WholeNumber.Between(1, 5);

        var emptied = isEmptyFirst ? ws.DataValidations.First() : ws.DataValidations.Last();
        if (clearRanges)
            emptied.ClearRanges();
        else
            emptied.RemoveRange(emptied.Ranges.Single());

        using var ms = new MemoryStream();
        wb.SaveAs(ms, new SaveOptions { ConsolidateDataValidationRanges = consolidate, ValidatePackage = true });

        using (var loaded = new XLWorkbook(ms))
            Assert.AreEqual(isEmptyFirst ? "C1:C3" : "A1:A3", loaded.Worksheets.Single().DataValidations.Single().Ranges.ToSpaceList());

        // The user can use the data validation again.
        emptied.AddRange(ws.Range("F1:F2"));
        wb.SaveAs(ms, validate: true);
        using (var loaded = new XLWorkbook(ms))
            CollectionAssert.AreEquivalent(new[] { isEmptyFirst ? "C1:C3" : "A1:A3", "F1:F2" }, loaded.Worksheets.Single().DataValidations.SelectMany(dv => dv.Ranges).Select(range => range.RangeAddress.ToString()));
    }

    [Test]
    public void Copy_to_a_cell_keeps_the_data_validation_of_the_other_areas()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddDataValidation(ws, "A1:A4 C1:C4", "B1>5");
        AddDataValidation(ws, "F9", "G9>7");

        ws.Cell("H1").CopyTo("A1");
        ws.Cell("F9").CopyTo("C1");

        Assert.AreEqual("A2:A4 C2:C4 B2>5 | F9:F9 G9>7 | C1:C1 D1>7", GetDataValidations(ws));

        ws.Cell("A2").CopyTo("C2");

        Assert.AreEqual("A2:A4 C2:C4 B2>5 | F9:F9 G9>7 | C1:C1 D1>7", GetDataValidations(ws));
    }

    [TestCase("A1:A3", "A1:A3", "D5", "A1:A3 B1>5 | D5:D7 E5>5")]
    [TestCase("A1:A3 C1:C3", "A2:C3", "D5", "A1:A3 C1:C3 B1>5 | D5:D6 F5:F6 E5>5")]
    [TestCase("A1:A10", "A5:A6", "A1", "A3:A10 B3>5 | A1:A2 B1>5")]
    [TestCase("A1:A4", "A2:A4", "A1", "A4:A4 B4>5 | A1:A3 B1>5")]
    public void Copy_of_a_range_moves_the_formula_of_the_data_validation(string areas, string copied, string target, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddDataValidation(ws, areas, "B1>5");

        ws.Range(copied).CopyTo(ws.Cell(target));

        Assert.AreEqual(expected, GetDataValidations(ws));
    }

    [TestCase("A2:A4", "A1", "A4:A4 B4>5 | A1:A3 B1>5")]
    [TestCase("A1:A3", "A2", "A1:A1 B1>5 | A2:A4 B2>5")]
    [TestCase("A1:A4", "A1", "A1:A4 B1>5")]
    public void Copy_of_a_range_over_its_source_keeps_the_conditional_format(string copied, string target, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        AddConditionalFormat(ws, "A1:A4", "B1>5");

        ws.Range(copied).CopyTo(ws.Cell(target));

        Assert.AreEqual(expected, GetConditionalFormats(ws));
    }

    [TestCase(true)]
    [TestCase(false)]
    public void New_conditional_format_stays_after_the_parts_of_a_loaded_one(bool consolidate)
    {
        using var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            AddConditionalFormat(ws, "A1:C3", "$E1>1");
            AddConditionalFormat(ws, "A1:C3", "$E1>2");
            wb.SaveAs(ms, validate: true);
        }

        using (var wb = new XLWorkbook(ms))
        {
            var ws = wb.Worksheets.Single();
            AddConditionalFormat(ws, "A1:C3", "$E1>3");
            ws.Range("A1:A1").InsertRowsAbove(1);
            wb.SaveAs(ms, new SaveOptions { ConsolidateConditionalFormatRanges = consolidate, ValidatePackage = true });
        }

        using var loaded = new XLWorkbook(ms);
        Assert.AreEqual(
            "A2:A4 $E1>1 | B1:C3 $E1>1 | A2:A4 $E1>2 | B1:C3 $E1>2 | A2:A4 $E1>3 | B1:C3 $E1>3",
            GetConditionalFormats(loaded.Worksheets.Single()));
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

        Assert.AreEqual("D5:D6 A1:A3 E5>5", GetDataValidations(ws.CopyTo("Copy")));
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
