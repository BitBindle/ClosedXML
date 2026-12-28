using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The results with the note "Recorded" are from Excel 16.0. The repository DnaCalc/DnaCalc has them.
/// </summary>
[TestFixture]
[Issue("382")]
[SetCulture("en-US")]
public class DataTableTests
{
    // Recorded
    [Test]
    public void Table_has_the_result_of_the_formula_for_each_input_value()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet(1);

        Assert.AreEqual("15|1;25|4;35|9", GetText(ws, "B4:C6"));
        Assert.AreEqual("100|200|300", GetText(ws, "E3:G3"));
        Assert.AreEqual("7001|8001;7002|8002", GetText(ws, "B11:C12"));
        Assert.AreEqual(75, ws.Cell("E10").Value);
        Assert.AreEqual(76, ws.Cell("E11").Value);
    }

    // Recorded
    [Test]
    public void Change_of_a_cell_that_the_formulas_read_changes_the_table()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet(1);
        wb.RecalculateAllFormulas();

        ws.Cell("C1").Value = 6;

        Assert.IsTrue(ws.Cell("C5").NeedsRecalculation);
        Assert.AreEqual(26, ws.Cell("B5").Value);
        Assert.AreEqual(79, ws.Cell("E11").Value);
        Assert.AreEqual("100|200|300", GetText(ws, "E3:G3"));
        Assert.AreEqual(2, ws.Cell("B1").Value);
        Assert.AreEqual(26, ws.Cell("B3").Value);
    }

    [Test]
    public void Table_of_a_file_keeps_its_values_until_a_cell_changes()
    {
        using var stream = new MemoryStream();
        using (var wb = CreateWorkbook())
        {
            wb.RecalculateAllFormulas();
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        stream.Position = 0;
        using var loaded = new XLWorkbook(stream);
        var ws = (XLWorksheet)loaded.Worksheet(1);

        Assert.IsFalse(ws.Cell("B5").NeedsRecalculation);
        ws.Cell("A5").Value = 20;
        Assert.AreEqual("15|1;205|400;35|9", GetText(ws, "B4:C6"));

        ws.Cell("C1").Value = 6;
        using var changed = new MemoryStream();
        loaded.SaveAs(changed, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        changed.Position = 0;
        using var reloaded = new XLWorkbook(changed);
        Assert.AreEqual("16|1;206|400;36|9", GetText((XLWorksheet)reloaded.Worksheet(1), "B4:C6"));
    }

    // Recorded
    [TestCase("SEQUENCE(1,2,A1)", "A1*10+C1", "2;12;56;67")]
    [TestCase("SEQUENCE(1,A1)", "COUNT(B1:J1)*100+COUNT(B1#)", ";101;505;606")]
    [TestCase("SEQUENCE(1,7-A1)", "G1+COUNT(B1:J1)*100", "2;606;200;100")]
    public void Spill_range_has_the_size_for_the_input_value(string array, string formula, string expected)
    {
        using var wb = CreateSpillWorkbook(array, formula);

        Assert.AreEqual(expected, GetText((XLWorksheet)wb.Worksheet(1), "C1:C1") + ";" + GetText((XLWorksheet)wb.Worksheet(1), "D2:D4"));
    }

    // Recorded
    [Test]
    public void Cell_with_a_value_blocks_the_spill_for_an_input_value()
    {
        using var wb = CreateSpillWorkbook("SEQUENCE(1,A1)", "IFERROR(SUM(B1#),-1)");
        wb.Worksheet(1).Cell("G1").Value = 9;

        Assert.AreEqual("1;15;-1", GetText((XLWorksheet)wb.Worksheet(1), "D2:D4"));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Change_of_a_blocking_cell_calculates_the_table_again(bool isLoaded)
    {
        using var stream = new MemoryStream();
        var wb = CreateSpillWorkbook("SEQUENCE(1,A1)", "IFERROR(SUM(B1#),-1)");
        try
        {
            var ws = (XLWorksheet)wb.Worksheet(1);
            Assert.AreEqual("1;15;21", GetText(ws, "D2:D4"));
            if (isLoaded)
            {
                wb.SaveAs(stream);
                wb.Dispose();
                wb = new XLWorkbook(stream);
                ws = (XLWorksheet)wb.Worksheet(1);
            }

            ws.Cell("G1").Value = 9;
            Assert.AreEqual("1;15;-1", GetText(ws, "D2:D4"));

            ws.Cell("G1").Clear();
            Assert.AreEqual("1;15;21", GetText(ws, "D2:D4"));

            ws.Range("F1:F2").Merge();
            Assert.AreEqual("1;-1;-1", GetText(ws, "D2:D4"));

            ws.Range("F1:F2").Unmerge();
            Assert.AreEqual("1;15;21", GetText(ws, "D2:D4"));

            ws.Range("G1:H2").CreateTable();
            Assert.AreEqual("1;15;-1", GetText(ws, "D2:D4"));

            // The table does not need this cell.
            ws.Cell("J1").Value = 9;
            Assert.IsFalse(ws.Cell("D3").NeedsRecalculation);
        }
        finally
        {
            wb.Dispose();
        }
    }

    // The change is the first one after the load, and it changes no value.
    [TestCase("merge", "1;-1;-1")]
    [TestCase("unmerge", "1;15;21")]
    [TestCase("table", "1;15;-1")]
    [TestCase("none", "1;15;21")]
    public void Loaded_table_is_calculated_after_a_change_of_its_spill_area(string change, string expected)
    {
        using var stream = new MemoryStream();
        using (var original = CreateSpillWorkbook("SEQUENCE(1,A1)", "IFERROR(SUM(B1#),-1)"))
        {
            var sheet = original.Worksheet(1);
            sheet.Range("G2:H2").Merge();
            sheet.Range("L1:M2").CreateTable();
            if (change == "unmerge")
                sheet.Range("F1:F2").Merge();

            original.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var wb = new XLWorkbook(stream);
        var ws = (XLWorksheet)wb.Worksheet(1);
        switch (change)
        {
            case "merge":
                ws.Range("F1:F2").Merge();
                break;
            case "unmerge":
                ws.Range("F1:F2").Unmerge();
                break;
            case "table":
                ws.Range("G1:H2").CreateTable();
                break;
        }

        Assert.AreEqual(change != "none", ws.Cell("D3").NeedsRecalculation);
        Assert.AreEqual(expected, GetText(ws, "D2:D4"));
    }

    [Test]
    public void Database_function_does_not_accept_a_criterion_without_a_label_in_a_spill_range()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Range("A8:A10").Cells().ForEach(cell => cell.Value = cell.Address.RowNumber == 8 ? "Value" : cell.Address.RowNumber);
        ws.Cell("F1").SetDynamicFormulaA1("IF(SEQUENCE(MAX(A1,1))=1,\"Other\",\"x\")");
        ws.Cell("D2").FormulaA1 = "DSUM(A8:A10,1,F1:F2)";
        ws.Cell("C3").Value = 2;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D3"), Point.Parse("A1"), false, false));
        var resultOfTable = ws.Cell("D3").Value;

        ws.Cell("A1").Value = 2;

        Assert.AreEqual(ws.Cell("D2").Value, resultOfTable);
        Assert.AreEqual(XLError.IncompatibleValue, resultOfTable);
    }

    [Test]
    public void Blocking_cell_can_be_in_a_renamed_sheet_or_a_moved_row()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet("Table");
        var other = wb.AddWorksheet("Other");
        ws.Cell("A1").Value = 1;
        other.Cell("B1").SetDynamicFormulaA1("SEQUENCE(1,Table!A1)");
        ws.Cell("D2").FormulaA1 = "IFERROR(SUM(Other!B1#),-1)";
        ws.Cell("C3").Value = 5;
        ws.Cell("C4").Value = 6;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false));
        Assert.AreEqual("1;15;21", GetText(ws, "D2:D4"));

        other.Name = "Renamed";
        other.Cell("G1").Value = 9;
        Assert.AreEqual("1;15;-1", GetText(ws, "D2:D4"));

        ws.Name = "Renamed table";
        other.Cell("F1").Value = 9;
        Assert.AreEqual("1;-1;-1", GetText(ws, "D2:D4"));

        other.Row(1).InsertRowsAbove(1);
        other.Range("F2:G2").Clear();
        Assert.AreEqual("1;15;21", GetText(ws, "D2:D4"));
    }

    [Test]
    public void Cell_of_a_spill_range_for_an_input_value_can_cause_a_cycle()
    {
        using var wb = CreateSpillWorkbook("SEQUENCE(1,A1,G1)", "SUM(B1#)");
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Cell("G1").FormulaA1 = "C1+1";

        Assert.That(() => GetText(ws, "D2:D4"), Throws.InvalidOperationException.With.Message.Contains("cycle"));
    }

    [Test]
    public void Table_can_depend_on_itself_only_for_an_input_value()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("D2").FormulaA1 = "IF(A1=5,F1,1)";
        ws.Cell("F1").FormulaA1 = "SUM(D3:D4)";
        ws.Cell("C3").Value = 4;
        ws.Cell("C4").Value = 5;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false));

        Assert.That(() => ws.Cell("D3").Value, Throws.InvalidOperationException.With.Message.Contains("cycle"));
    }

    [Test]
    public void Input_value_does_not_replace_the_formula_of_a_spill_range()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("SEQUENCE(3)");
        ws.Cell("D2").FormulaA1 = "SUM(A1:A3)";
        ws.Cell("C3").Value = 10;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D3"), Point.Parse("A1"), false, false));

        Assert.AreEqual("6;#REF!", GetText(ws, "D2:D3"));
    }

    [Test]
    public void Filter_uses_the_current_values_of_a_table()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("H1").Value = 10;
        ws.Cell("B3").FormulaA1 = "A1";
        ws.Cell("C3").FormulaA1 = "A1*H1";
        ws.Range("A4:A6").Cells().ForEach(cell => cell.Value = cell.Address.RowNumber);
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B4:C6"), Point.Parse("A1"), false, false));
        Assert.AreEqual("40;50;60", GetText(ws, "C4:C6"));
        ws.Cell("H1").Value = -10;

        ws.Range("A3:C6").SetAutoFilter().Column(3).AddFilter(-50);

        Assert.AreEqual("True;False;True", string.Join(";", ws.Rows(4, 6).Select(row => row.IsHidden)));
    }

    [TestCase("SUM(A1:A1048576)")] // Reads only used cells
    [TestCase("SUM((A1:A1048576)*1)")] // Reads all cells
    [TestCase("SUM(IFERROR(TRIMRANGE(A1:A9),0))")]
    [TestCase("SUMIF(A1:A1048576,\">0\")")]
    [TestCase("INDIRECT(\"A\"&1)")]
    [TestCase("Input")] // The name has a formula
    public void Input_cell_can_be_blank(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        wb.DefinedNames.Add("Input", "Sheet1!$A$1+0");
        ws.Cell("D2").SetDynamicFormulaA1(formula);
        ws.Cell("C3").Value = 5;
        ws.Cell("C4").Value = 6;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false));
        wb.RecalculateAllFormulas();

        Assert.AreEqual("0;5;6", GetText(ws, "D2:D4"));
        Assert.IsTrue(ws.Cell("A1").Value.IsBlank);
    }

    [TestCase("SUM(TRIMRANGE(A9:A1048576))", "A9")]
    [TestCase("SUM(TRIMRANGE(Z1:XFD1))", "Z1")]
    [TestCase("XLOOKUP(5,A1:A1048576,A1:A1048576,0)+XLOOKUP(6,A1:A1048576,A1:A1048576,0)", "A9")]
    public void Blank_input_cell_can_be_after_the_last_used_cell(string formula, string input)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("D2").FormulaA1 = formula;
        ws.Cell("C3").Value = 5;
        ws.Cell("C4").Value = 6;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse(input), false, false));

        Assert.AreEqual("5;6", GetText(ws, "D3:D4"));
    }

    // The dynamic array formula depends on the formula of the table, and the formula of the table reads cells near its spill range.
    [TestCase("SUM(C7:C9)*A1", "F1", "SEQUENCE(D5)", "3;6")] // The spill range is in a different column
    [TestCase("SUM(C7:C9)*A1", "C1", "SEQUENCE(D5)", "3;6")] // The spill range ends above the cells
    [TestCase("A1*C7", "B1", "SEQUENCE(1,D5)", "1;2")] // The cell has a constant
    [TestCase("SUM(A7:XFD7)*A1", "B1", "SEQUENCE(1,D5)", "1;2")]
    public void Spill_range_near_the_read_cells_is_not_a_cycle(string formula, string dynamicCell, string dynamicFormula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Range("C7:C9").Value = 1;
        ws.Cell("D5").FormulaA1 = formula;
        ws.Cell(dynamicCell).SetDynamicFormulaA1(dynamicFormula);
        AddTable(ws, "D5", 1, 2);
        wb.RecalculateAllFormulas();

        Assert.AreEqual(expected, GetText(ws, "B21:B22"));
    }

    [Test]
    public void Full_column_has_the_rows_of_a_spill_range_for_an_input_value()
    {
        // The largest spill range ends below all cells of the sheet.
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("D1").SetDynamicFormulaA1("SEQUENCE(A1)");
        AddTable(ws, "SUMPRODUCT(D:D*2)", 3, 100);
        wb.RecalculateAllFormulas();

        Assert.AreEqual("2;12;10100", GetText(ws, "B20:B22"));
    }

    [Test]
    public void Formula_uses_a_spill_range_that_waits_for_a_later_formula()
    {
        // D5 reads cells near the spill range of B1. B1 reads the spill range of H1, and H1 needs D5.
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Range("C7:C8").Value = 1;
        ws.Cell("D5").FormulaA1 = "SUM(C7:C9)*A1";
        ws.Cell("B1").SetDynamicFormulaA1("SEQUENCE(1,1,SUM(H2:H9))");
        ws.Cell("H1").SetDynamicFormulaA1("SEQUENCE(D5)");
        AddTable(ws, "D5*100+B1", 1, 2);
        wb.RecalculateAllFormulas();

        Assert.AreEqual(2, ws.Cell("B1").Value);
        Assert.AreEqual("202;409", GetText(ws, "B21:B22"));
    }

    [Test]
    public void Spill_range_that_changes_its_own_size_for_an_input_value_is_a_cycle()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("D5").FormulaA1 = "IF(COUNT(C7:C9)>0,1,A1)";
        ws.Cell("C1").SetDynamicFormulaA1("SEQUENCE(D5)");
        AddTable(ws, "D5", 6, 7);

        Assert.That(() => ws.Cell("B21").Value, Throws.InvalidOperationException.With.Message.Contains("cycle"));
    }

    [SetCulture("ja-JP")]
    [TestCase(false)]
    [TestCase(true)]
    public void Phonetic_reads_the_input_value(bool hasPhonetics)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        if (hasPhonetics)
        {
            var text = ws.Cell("A1").CreateRichText();
            text.AddText("東京");
            text.Phonetics.Add("とうきょう", 0, 2);
        }

        ws.Cell("B20").FormulaA1 = "PHONETIC(A1)";
        ws.Cell("A21").Value = "a";
        ws.Cell("A22").Value = "b";
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B21:B22"), Point.Parse("A1"), false, false));

        Assert.AreEqual((hasPhonetics ? "トウキョウ" : string.Empty) + ";a;b", GetText(ws, "B20:B22"));
    }

    [Test]
    public void Formulas_between_the_input_and_the_table_use_the_input_value()
    {
        // The formulas are in a different sheet, and each kind of formula is a part of the chain.
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet("Table");
        var other = wb.AddWorksheet("Other");
        ws.Cell("A1").Value = 1;
        other.Range("A1:A2").FormulaArrayA1 = "Table!A1*{1;10}";
        other.Cell("B1").SetDynamicFormulaA1("A1:A2+1");
        other.Cell("C1").FormulaA1 = "SUM(B1:B2)";
        other.Cell("C2").FormulaA1 = "100";
        ws.Cell("D2").FormulaA1 = "Other!C1+Other!C2";
        ws.Cell("C3").Value = 5;
        ws.Cell("C4").Value = 6;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false));

        Assert.AreEqual("113;157;168", GetText(ws, "D2:D4"));
        Assert.AreEqual(10, other.Cell("A2").Value);
    }

    [Test]
    public void Long_chain_of_formulas_does_not_need_a_deep_stack()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 0;
        for (var row = 2; row <= 5000; ++row)
            ws.Cell(row, 1).FormulaA1 = $"A{row - 1}+1";

        ws.Cell("D2").FormulaA1 = "A5000";
        ws.Cell("C3").Value = 5;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D3"), Point.Parse("A1"), false, false));

        Assert.AreEqual("4999;5004", GetText(ws, "D2:D3"));
    }

    [Test]
    public void Random_number_is_different_for_each_input_value()
    {
        // A simulation uses an input cell that no formula reads.
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("B1").FormulaA1 = "RAND()";
        ws.Cell("D2").FormulaA1 = "B1*1";
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D22"), Point.Parse("A1"), false, false));

        _ = ws.Cell("D3").Value;
        Assert.AreEqual(20, ws.Range("D3:D22").Cells().Select(x => x.Value.GetNumber()).Distinct().Count());
    }

    [TestCase("C7:C9")]
    [TestCase("G7:G9")]
    [TestCase("C:C")]
    public void Random_spill_range_can_use_a_formula_with_a_range(string range)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Range("C7:C9").Value = 2;
        ws.Range("G7:G9").Value = 2;
        ws.Cell("D5").FormulaA1 = $"SUMPRODUCT({range}*A1)";
        ws.Cell("F1").SetDynamicFormulaA1("RANDARRAY(20,1,0,D5)");
        ws.Cell("I2").FormulaA1 = "AVERAGE(F1#)";
        ws.Cell("H3").Value = 1;
        ws.Cell("H4").Value = 0;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("I3:I4"), Point.Parse("A1"), false, false));

        wb.RecalculateAllFormulas();

        Assert.That(ws.Cell("I3").Value.GetNumber(), Is.GreaterThan(0).And.LessThan(6));
        Assert.AreEqual(0, ws.Cell("I4").Value);
    }

    // The input cell and the spill range are to the right of all other cells.
    [TestCase("TEXTJOIN(\",\",TRUE,TOCOL(5:5,1))", "7;8")]
    [TestCase("SUM(TOCOL(J1:XFD1,1))", "1;3")]
    [TestCase("COLUMNS(TOCOL(J1:J1,1))&TEXTJOIN(\",\",TRUE,BYCOL(J1:N1,LAMBDA(x,SUM(x))))", "11,0,0,0,0;11,2,0,0,0")]
    public void Input_can_make_the_used_range_wider(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("J1").SetDynamicFormulaA1("SEQUENCE(1,IF(Z5=\"\",1,Z5-6))");
        ws.Cell("D2").FormulaA1 = formula;
        ws.Cell("C3").Value = 7;
        ws.Cell("C4").Value = 8;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("Z5"), false, false));

        Assert.AreEqual(expected, GetText(ws, "D3:D4"));
    }

    // Excel 16 for Windows has the results with an input cell in E or G. The cell I5 has a normal formula, so it can be an input cell.
    [TestCase("E5", "E6*10", "#REF!;#REF!;#REF!")]
    [TestCase("E5", "SUM(E5:E7)", "#REF!;#REF!;#REF!")]
    [TestCase("E6", "E6*10", "#REF!;#REF!;#REF!")]
    [TestCase("E6", "SUM(E5:E7)", "#REF!;#REF!;#REF!")]
    [TestCase("E6", "H1*10", "#REF!;#REF!;#REF!")]
    [TestCase("G6", "G6*10", "#REF!;#REF!;#REF!")]
    [TestCase("G5", "SUM(G5:G7)", "#REF!;#REF!;#REF!")]
    [TestCase("I5", "I5*10", "10;20;30")]
    // These results are not recorded. The array formulas in K5 and L5 have one cell.
    [TestCase("E8", "SUM(E5:E8)", "7;8;9")]
    [TestCase("K5", "K5*10", "10;20;30")]
    [TestCase("L5", "L5*10", "10;20;30")]
    [Issue("483")]
    public void Input_cell_in_an_array_gives_an_error(string input, string formula, string expected)
    {
        using var stream = new MemoryStream();
        using (var wb = CreateArrayWorkbook(formula))
        {
            var ws = (XLWorksheet)wb.Worksheet(1);
            SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B6:B8"), Point.Parse(input), false, false));
            Assert.AreEqual(expected, GetText(ws, "B6:B8"));
            wb.SaveAs(stream);
        }

        stream.Position = 0;
        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(expected, GetText((XLWorksheet)loaded.Worksheet(1), "B6:B8"));
    }

    // The results are not recorded.
    [TestCase("E6", "H1")]
    [TestCase("H1", "E6")]
    [Issue("483")]
    public void One_input_cell_of_two_in_an_array_gives_an_error(string input1, string input2)
    {
        using var wb = CreateArrayWorkbook("H1*10");
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Cell("A5").FormulaA1 = "H1*10";
        SetTable(ws, XLCellFormula.DataTable2D(Area.Parse("B6:B8"), Point.Parse(input1), false, Point.Parse(input2), false));
        Assert.AreEqual("#REF!;#REF!;#REF!", GetText(ws, "B6:B8"));
    }

    // The results are not recorded.
    [Test]
    [Issue("483")]
    public void Change_of_an_array_at_the_input_cell_calculates_the_table_again()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("H1").Value = 1;
        ws.Cell("E5").SetDynamicFormulaA1("SEQUENCE(H1)");
        ws.Cell("B5").FormulaA1 = "E6*10";
        ws.Cell("A6").Value = 1;
        ws.Cell("A7").Value = 2;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B6:B7"), Point.Parse("E6"), false, false));
        Assert.AreEqual("10;20", GetText(ws, "B6:B7"));

        ws.Cell("H1").Value = 3;
        Assert.AreEqual("#REF!;#REF!", GetText(ws, "B6:B7"));

        ws.Cell("H1").Value = 1;
        Assert.AreEqual("10;20", GetText(ws, "B6:B7"));

        ws.Range("E6:F6").FormulaArrayA1 = "H1+{1,2}";
        Assert.AreEqual("#REF!;#REF!", GetText(ws, "B6:B7"));

        ws.Range("E6:F6").Clear();
        Assert.AreEqual("10;20", GetText(ws, "B6:B7"));

        ws.Cell("H1").Value = 2;
        wb.RecalculateAllFormulas();
        Assert.AreEqual("#REF!;#REF!", GetText(ws, "B6:B7"));
    }

    // Excel 16 for Windows has the error for this layout. The calculation after a load is not recorded.
    [Test]
    [Issue("483")]
    public void Loaded_table_is_calculated_after_an_array_gets_or_loses_the_input_cell([Values] bool isError)
    {
        using var stream = new MemoryStream();
        using (var original = new XLWorkbook())
        {
            var sheet = (XLWorksheet)original.AddWorksheet();
            sheet.Cell("J1").Value = isError ? 3 : 1;
            sheet.Cell("H1").Value = 4;
            sheet.Cell("E5").SetDynamicFormulaA1("SEQUENCE(J1)");
            sheet.Cell("B5").FormulaA1 = "H1*10";
            SetTable(sheet, XLCellFormula.DataTable1D(Area.Parse("B6:B8"), Point.Parse("E6"), false, false));
            original.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var wb = new XLWorkbook(stream);
        var ws = (XLWorksheet)wb.Worksheet(1);
        Assert.IsFalse(ws.Cell("B6").NeedsRecalculation);
        Assert.AreEqual(isError ? "#REF!;#REF!;#REF!" : "40;40;40", GetText(ws, "B6:B8"));

        ws.Cell("J1").Value = isError ? 1 : 3;
        Assert.AreEqual(isError ? "40;40;40" : "#REF!;#REF!;#REF!", GetText(ws, "B6:B8"));
    }

    [Test]
    [Issue("483")]
    public void New_array_at_the_input_cell_calculates_a_loaded_table_again()
    {
        using var stream = new MemoryStream();
        using (var original = new XLWorkbook())
        {
            var sheet = (XLWorksheet)original.AddWorksheet();
            sheet.Cell("H1").Value = 4;
            sheet.Cell("B5").FormulaA1 = "H1*10";
            SetTable(sheet, XLCellFormula.DataTable1D(Area.Parse("B6:B7"), Point.Parse("E6"), false, false));
            original.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var wb = new XLWorkbook(stream);
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Range("E6:F6").FormulaArrayA1 = "H1+{1,2}";
        Assert.AreEqual("#REF!;#REF!", GetText(ws, "B6:B7"));
    }

    [Test]
    public void Value_above_the_table_can_replace_a_formula()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1+1";
        ws.Cell("D2").Value = "constant";
        ws.Cell("E2").FormulaA1 = "A1&\"!\"";
        ws.Cell("C3").Value = "x";
        ws.Cell("C4").FormulaA1 = "A1+1";
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:E5"), Point.Parse("A1"), false, false));

        Assert.AreEqual("constant|x!;constant|3!;constant|!", GetText(ws, "D3:E5"));
    }

    [Test]
    public void Deleted_input_cell_replaces_no_value()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").Value = 2;
        ws.Cell("C2").FormulaA1 = "A1*10+B1";
        ws.Cell("D2").Value = 5;
        ws.Cell("C3").Value = 7;
        SetTable(ws, XLCellFormula.DataTable2D(Area.Parse("D3:D3"), Point.Parse("A1"), false, Point.Parse("B1"), true));

        Assert.AreEqual(52, ws.Cell("D3").Value);
    }

    [Test]
    public void Table_that_depends_on_itself_is_a_cycle()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("D2").FormulaA1 = "SUM(D3:D4)+A1";
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false));

        Assert.That(() => ws.Cell("D3").Value, Throws.InvalidOperationException.With.Message.Contains("cycle"));
    }

    [Test]
    public void Cycle_for_one_input_value_stops_the_calculation()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("B1").FormulaA1 = "IF(A1>0,B2,1)";
        ws.Cell("B2").FormulaA1 = "B1+1";
        ws.Cell("D2").FormulaA1 = "B1";
        ws.Cell("C3").Value = 5;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D3"), Point.Parse("A1"), false, false));

        Assert.That(() => ws.Cell("D3").Value, Throws.InvalidOperationException.With.Message.Contains("cycle"));
    }

    [Test]
    public void Table_that_uses_a_different_table_is_not_supported()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Cell("J2").FormulaA1 = "B4";
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("J3:J3"), Point.Parse("C1"), false, false));

        Assert.That(() => ws.Cell("J3").Value, Throws.TypeOf<NotImplementedException>());
    }

    [Test]
    public void Table_without_a_row_above_it_can_not_be_calculated()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B1:B2"), Point.Parse("D1"), false, false));

        Assert.That(() => ws.Cell("B2").Value, Throws.InvalidOperationException.With.Message.Contains("no cells"));
    }

    // The formula is before the table and does not read the cell with the formula of the table.
    [TestCase("SUM(C4:C6)", 14)]
    [TestCase("SUM(B5:B6,C5)", 64)]
    [TestCase("SUMIF(C4:C6,\">1\")", 13)]
    [TestCase("COUNTIF(C5:C6,\"\")", 0)]
    [TestCase("SUBTOTAL(9,C4:C6)", 14)]
    [TestCase("ROWS(TRIMRANGE(C4:C9))", 3)]
    [TestCase("MATCH(9,C1:C6,0)", 6)]
    [TestCase("SUMPRODUCT(C4:C6*1)", 14)]
    public void Formula_reads_blank_cells_of_a_table_without_results(string formula, double expected)
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Cell("A1").FormulaA1 = formula;
        Assert.AreEqual(expected, ws.Evaluate(formula));

        using var other = CreateWorkbook();
        other.Worksheet(1).Cell("A1").FormulaA1 = formula;
        other.RecalculateAllFormulas();
        Assert.AreEqual(expected, other.Worksheet(1).Cell("A1").Value);
    }

    [Test]
    public void Formula_reads_the_last_blank_cells_of_a_table_without_results()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("C2").FormulaA1 = "A1+1";

        // The input values in B3:B6 are blank, so no cell is below the first row of the table.
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("C3:C6"), Point.Parse("A1"), false, false));
        ws.Cell("A2").FormulaA1 = "SUMPRODUCT(C4:C9*1)";

        wb.RecalculateAllFormulas();

        Assert.AreEqual(3, ws.Cell("A2").Value);
    }

    [Test]
    public void New_formula_above_a_column_of_the_table_changes_a_formula_that_reads_the_column()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Cell("C3").Clear();
        ws.Cell("A1").FormulaA1 = "SUM(C4:C6)";
        wb.RecalculateAllFormulas();
        Assert.AreEqual(0, ws.Cell("A1").Value);

        ws.Cell("C3").FormulaA1 = "B1^2";
        wb.RecalculateAllFormulas();

        Assert.AreEqual(14, ws.Cell("A1").Value);
    }

    [Test]
    public void File_can_have_a_table_without_values()
    {
        using var stream = new MemoryStream();
        using (var wb = CreateWorkbook())
        {
            wb.Worksheet(1).Cell("A1").FormulaA1 = "SUM(C4:C6)";
            wb.SaveAs(stream);
        }

        PackageEditor.Edit(stream, "xl/worksheets/sheet1.xml", xml => Regex.Replace(xml, "(</x:f>|<x:f [^>]*/>)<x:v>[^<]*</x:v>", "$1"));
        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();

        Assert.AreEqual(14, loaded.Worksheet(1).Cell("A1").Value);
        Assert.AreEqual("15|1;25|4;35|9", GetText((XLWorksheet)loaded.Worksheet(1), "B4:C6"));
    }

    // The ranges of D1 and B3 need the cell D3.
    [TestCase(1, "SEQUENCE(A1)", "SEQUENCE(1,A1)", 3)]
    public void Two_spill_ranges_that_need_the_same_cell_for_an_input_value_are_not_supported(int current, string column, string row, int input)
    {
        using var wb = CreateOverlapWorkbook(current, column, row, input);

        Assert.That(() => wb.Worksheet(1).Cell("H11").Value, Throws.TypeOf<NotImplementedException>().With.Message.Contains("spill range"));
    }

    // The range of D1 has the cell D3 in the workbook, so B3 is an error there.
    [TestCase(3, "SEQUENCE(A1)", "SEQUENCE(1,3)", 1, "7", "#SPILL!")]
    [TestCase(3, "SEQUENCE(A1)", "SEQUENCE(1,3)", 4, "#SPILL!", "#SPILL!")]
    // The range of B3 does not change and has the cell D3.
    [TestCase(1, "SEQUENCE(A1)", "SEQUENCE(1,3)", 3, "#SPILL!", "7")]
    [TestCase(1, "SEQUENCE(A1)", "SEQUENCE(1,3)", 2, "9", "7")]
    // Both ranges change. B3 has the cell D3 in the workbook.
    [TestCase(1, "SEQUENCE(A1)", "SEQUENCE(1,3,A1)", 3, "#SPILL!", "7")]
    [TestCase(1, "SEQUENCE(A1)", "SEQUENCE(1,3,A1)", 2, "12", "7")]
    public void Spill_range_blocks_a_different_spill_range_for_an_input_value(int current, string column, string row, int input, string expected, string expectedNow)
    {
        using var wb = CreateOverlapWorkbook(current, column, row, input);
        var ws = wb.Worksheet(1);

        Assert.AreEqual(expectedNow, ws.Cell("H10").Value.ToString());
        Assert.AreEqual(expected, ws.Cell("H11").Value.ToString());

        // The result is the same after a change of the input cell, if the formula of the table does not have an error.
        ws.Cell("A1").Value = input;
        if (expected != "#SPILL!")
            Assert.AreEqual(expected, ws.Cell("H10").Value.ToString());
    }

    [Test]
    public void File_can_have_a_spill_range_that_blocks_a_different_one()
    {
        using var stream = new MemoryStream();
        using (var wb = CreateOverlapWorkbook(3, "SEQUENCE(A1)", "SEQUENCE(1,3)", 1))
        {
            wb.RecalculateAllFormulas();
            wb.SaveAs(stream);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.Worksheet(1).Cell("G11").Value = 2;

        Assert.AreEqual(9, loaded.Worksheet(1).Cell("H11").Value);
    }

    [TestCase("SUBTOTAL(9,B1:B10)")]
    [TestCase("AGGREGATE(9,0,B1:B10)")]
    public void Subtotal_ignores_the_spill_range_of_a_subtotal_for_an_input_value(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("F1").Value = 5;
        ws.Cell("B9").Value = 100;
        ws.Cell("B1").SetDynamicFormulaA1("SEQUENCE(A1,1,SUBTOTAL(9,F1:F3))");
        ws.Cell("H10").FormulaA1 = formula;
        ws.Cell("G11").Value = 3;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("H11:H11"), Point.Parse("A1"), false, false));

        Assert.AreEqual(100, ws.Cell("H11").Value);
    }

    [Test]
    public void Formula_of_a_branch_that_an_input_value_does_not_use_has_no_effect()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").FormulaA1 = "IF(A1=2,INDIRECT(\"B2\"),A1*10)";
        ws.Cell("B2").FormulaA1 = "IF(A1=2,5,B1)";
        ws.Cell("H10").FormulaA1 = "IF(A1=2,B1,B2)";
        ws.Cell("G11").InsertData(new[] { 1, 2, 3, 2 });
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("H11:H14"), Point.Parse("A1"), false, false));

        Assert.AreEqual("10;5;30;5", GetText(ws, "H11:H14"));
    }

    [Test]
    public void Blank_cell_of_a_table_blocks_a_spill()
    {
        using var wb = CreateWorkbook();
        var ws = (XLWorksheet)wb.Worksheet(1);
        ws.Cell("A6").Clear();
        ws.Cell("A6").SetDynamicFormulaA1("{3,4}");

        wb.RecalculateAllFormulas();

        Assert.AreEqual(XLError.Spill, ws.Cell("A6").Value);
    }

    [Test]
    public void Cancellation_stops_the_calculation()
    {
        using var cancellation = new CancellationTokenSource();
        using var wb = CreateWorkbook(new LoadOptions { CancellationToken = cancellation.Token });
        cancellation.Cancel();

        Assert.That(() => wb.Worksheet(1).Cell("B4").Value, Throws.InstanceOf<OperationCanceledException>());
    }

    private static XLWorkbook CreateWorkbook(LoadOptions options = null)
    {
        var wb = new XLWorkbook(options ?? new LoadOptions());
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("B1").Value = 2;
        ws.Cell("C1").Value = 5;

        // The input values are in a column.
        ws.Cell("B3").FormulaA1 = "B1*10+C1";
        ws.Cell("C3").FormulaA1 = "B1^2";
        ws.Cell("A4").InsertData(new[] { 1, 2, 3 });
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B4:C6"), Point.Parse("B1"), false, false));

        // The input values are in a row.
        ws.Cell("D3").FormulaA1 = "C1*100";
        ws.Cell("E2").InsertData(new[] { 1, 2, 3 }, transpose: true);
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("E3:G3"), Point.Parse("C1"), false, true));

        // The table has two inputs.
        ws.Cell("A10").FormulaA1 = "B1*1000+C1";
        ws.Cell("B10").InsertData(new[] { 7, 8 }, transpose: true);
        ws.Cell("A11").InsertData(new[] { 1, 2 });
        SetTable(ws, XLCellFormula.DataTable2D(Area.Parse("B11:C12"), Point.Parse("B1"), false, Point.Parse("C1"), false));

        ws.Cell("E10").FormulaA1 = "SUM(B4:B6)";
        ws.Cell("E11").FormulaA1 = "E10+1";
        return wb;
    }

    private static XLWorkbook CreateOverlapWorkbook(int current, string column, string row, int input)
    {
        var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = current;
        ws.Cell("D1").SetDynamicFormulaA1(column);
        ws.Cell("B3").SetDynamicFormulaA1(row);

        // The first calculated range keeps the cells.
        _ = current == 1 ? ws.Cell("B3").Value : ws.Cell("D1").Value;
        ws.Cell("H10").FormulaA1 = "SUM(B3#)+SUM(D1#)";
        ws.Cell("G11").Value = input;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("H11:H11"), Point.Parse("A1"), false, false));
        return wb;
    }

    private static XLWorkbook CreateArrayWorkbook(string formula)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("H1").Value = 4;
        ws.Cell("E5").SetDynamicFormulaA1("SEQUENCE(3)");
        ws.Range("G5:G7").FormulaArrayA1 = "E5:E7*2";
        ws.Cell("I5").FormulaA1 = "H1+1";
        ws.Range("K5:K5").FormulaArrayA1 = "H1+1";
        ws.Cell("L5").SetDynamicFormulaA1("H1+1");
        ws.Cell("B5").FormulaA1 = formula;
        ws.Cell("A6").InsertData(new[] { 1, 2, 3 });
        return wb;
    }

    private static XLWorkbook CreateSpillWorkbook(string array, string formula)
    {
        var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").SetDynamicFormulaA1(array);
        ws.Cell("D2").SetDynamicFormulaA1(formula);
        ws.Cell("C3").Value = 5;
        ws.Cell("C4").Value = 6;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("D3:D4"), Point.Parse("A1"), false, false));
        return wb;
    }

    private static void AddTable(XLWorksheet ws, string formula, int firstInput, int secondInput)
    {
        ws.Cell("B20").FormulaA1 = formula;
        ws.Cell("A21").Value = firstInput;
        ws.Cell("A22").Value = secondInput;
        SetTable(ws, XLCellFormula.DataTable1D(Area.Parse("B21:B22"), Point.Parse("A1"), false, false));
    }

    private static void SetTable(XLWorksheet ws, XLCellFormula table)
    {
        table.IsDirty = true;
        ws.SetDataTable(table);
    }

    private static string GetText(XLWorksheet ws, string range)
    {
        return string.Join(";", ws.Range(range).Rows().Select(row => string.Join("|", row.Cells().Select(x => x.Value.ToString()))));
    }
}
