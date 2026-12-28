using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests for changes of a field: its name in the cell, in the table part and in the formulas, and its total.
/// </summary>
[TestFixture]
public class TableFieldChangeTests
{
    private static readonly TestCaseData[] Renames =
    [
        Rename("name", ws => ws.Table("T").Field("A").Name = "Z"),
        Rename("name without a header row", ws => ws.Table("T").SetShowHeaderRow(false).Field("A").Name = "Z"),
        Rename("cell value", ws => ws.Cell("A1").Value = "Z"),
        Rename("value of cells", ws => ws.Cells("A1").Value = "Z"),
        Rename("value of a range", ws => ws.Range("A1:A1").Value = "Z"),
        Rename("rich text", ws => ws.Cell("A1").CreateRichText().ClearText().AddText("Z")),
        Rename("changed rich text", ws => ws.Cell("A1").GetRichText().ClearText().AddText("Z")),
        Rename("inserted data", ws => ws.Cell("A1").InsertData(new[] { "Z" })),
        Rename("copied cell", ws =>
        {
            ws.Cell("K1").Value = "Z";
            ws.Cell("K1").CopyTo(ws.Cell("A1"));
        }),
        Rename("copied range", ws =>
        {
            ws.Cell("K1").Value = "Z";
            ws.Range("K1:K1").CopyTo(ws.Cell("A1"));
        }),
        Rename("clear", ws =>
        {
            ws.Cell("A1").Clear(XLClearOptions.Contents);
            Assert.AreEqual("SUM(T[Column1])", ws.Cell("F1").FormulaA1);
            ws.Table("T").Field("Column1").Name = "Z";
        }),
        Rename("clear of a range", ws =>
        {
            ws.Range("A1:A1").Clear(XLClearOptions.Contents);
            ws.Table("T").Field("Column1").Name = "Z";
        }),
    ];

    private static TestCaseData Rename(string name, Action<IXLWorksheet> rename) => new TestCaseData(rename).SetArgDisplayNames(name);

    [TestCaseSource(nameof(Renames))]
    [Issue("230")]
    public void Formulas_use_the_new_name_of_a_field(Action<IXLWorksheet> rename)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(T[B])";
        Assert.AreEqual(6, ws.Cell("F1").Value);

        rename(ws);

        Assert.AreEqual("SUM(T[Z])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual(6, ws.Cell("F1").Value);
        Assert.AreEqual("SUM(T[B])", ws.Cell("F2").FormulaA1);
        Assert.AreEqual(6, ws.Cell("F2").Value);
    }

    [Test]
    [Issue("230")]
    public void Transpose_puts_the_new_names_in_the_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("F1").FormulaA1 = "SUM(T[B])";

        ws.Range("A1:B2").Transpose(XLTransposeOptions.ReplaceCells);

        Assert.AreEqual("SUM(T[3])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual(6, ws.Cell("F1").Value);
    }

    [TestCase("SUM(T[A])", "SUM(T[Z])")]
    [TestCase("SUM( t[a] )", "SUM( t[Z] )")]
    [TestCase("SUM(T[[A]:[B]])", "SUM(T[[Z]:[B]])")]
    [TestCase("SUM(T[[B]:[A]])", "SUM(T[[B]:[Z]])")]
    [TestCase("T[[#Headers],[A]]", "T[[#Headers],[Z]]")]
    [TestCase("SUM(T[[#All],[A]])", "SUM(T[[#All],[Z]])")]
    [TestCase("SUM(T[#Data])", "SUM(T[#Data])")]
    [TestCase("SUM(T[])&\"T[A]\"", "SUM(T[])&\"T[A]\"")]
    [TestCase("SUM(TT[A])", "SUM(TT[A])")]
    [TestCase("SUM([A])", "SUM([A])", Description = "Only a cell of the table can omit the name of the table.")]
    [Issue("230")]
    public void Only_references_to_the_field_change(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("F1").FormulaA1 = formula;

        ws.Table("T").Field("A").Name = "Z";

        Assert.AreEqual(expected, ws.Cell("F1").FormulaA1);
    }

    [Test]
    [Issue("230")]
    public void All_formulas_of_the_workbook_use_the_new_name()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = wb.AddWorksheet("Other");
        ws.Cell("A1").FormulaA1 = "SUM(T[A])";
        ws.Range("B1:B3").FormulaArrayA1 = "T[A]*2";
        ws.Cell("C1").SetDynamicFormulaA1("T[A]");
        ws.Cell("D1").FormulaA1 = "SUM(WorkbookName)+SUM(SheetName)";
        wb.DefinedNames.Add("WorkbookName", "T[A]");
        ws.DefinedNames.Add("SheetName", "T[A]");
        ws.Range("F1:F2").AddConditionalFormat().WhenIsTrue("F1>SUM(T[A])").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("F1:F2").CreateDataValidation().WholeNumber.Between("=MIN(T[A])", "MAX(T[B])");
        var otherTable = ws.Cell("H1").InsertData(new object[] { ("X", "Y"), (1, 2) }).CreateTable("Other");
        otherTable.ShowTotalsRow = true;
        otherTable.Field("X").TotalsRowFormulaA1 = "SUM(T[A])";
        otherTable.Field("Y").TotalsRowFormulaA1 = "MAX(T[A])";
        otherTable.ShowTotalsRow = false;

        table.Field("A").Name = "Z";

        otherTable.ShowTotalsRow = true;
        Assert.AreEqual("SUM(T[Z])", ws.Cell("A1").FormulaA1);
        Assert.AreEqual("T[Z]*2", ws.Cell("B3").FormulaA1);
        Assert.AreEqual("T[Z]", ws.Cell("C1").FormulaA1);
        Assert.AreEqual("T[Z]", wb.DefinedName("WorkbookName").RefersTo);
        Assert.AreEqual("T[Z]", ws.DefinedName("SheetName").RefersTo);
        Assert.AreEqual("F1>SUM(T[Z])", ws.ConditionalFormats.Single().Values.Single().Value.Value);
        Assert.AreEqual(("MIN(T[Z])", "MAX(T[B])"), (ws.DataValidations.Single().MinValue, ws.DataValidations.Single().MaxValue));
        Assert.AreEqual("SUM(T[Z])", otherTable.Field("X").TotalsRowFormulaA1);
        Assert.AreEqual("MAX(T[Z])", otherTable.Field("Y").TotalsRowFormulaA1);
        CollectionAssert.AreEqual(new XLCellValue[] { 6, 6, 3, 12, 6 }, new[] { "A1", "B1", "C1", "D1", "H3" }.Select(address => ws.Cell(address).Value));
    }

    [TestCase("T[A]")]
    [TestCase("IF(TRUE,T[A],0)")]
    [Issue("230")]
    public void Formulas_calculate_changed_data_cells_after_a_rename(string nameFormula)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        wb.DefinedNames.Add("Name", nameFormula);
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(Name)";
        wb.RecalculateAllFormulas();

        table.Field("A").Name = "Z";
        Assert.AreEqual((6, 6), (ws.Cell("F1").Value.GetNumber(), ws.Cell("F2").Value.GetNumber()));
        ws.Cell("A2").Value = 10;
        Assert.AreEqual((13, 13), (ws.Cell("F1").Value.GetNumber(), ws.Cell("F2").Value.GetNumber()));

        // A formula from before the rename must not stay in the dependencies.
        ws.Cell("B1").Value = "A";
        ws.Cell("B2").Value = 100;
        Assert.AreEqual((13, 13), (ws.Cell("F1").Value.GetNumber(), ws.Cell("F2").Value.GetNumber()));
    }

    [Test]
    [Issue("230")]
    public void Formulas_of_the_table_use_the_new_name_without_the_name_of_the_table()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("B").TotalsRowFormulaA1 = "SUM([A])+SUM([B])";

        table.Field("A").Name = "Z";

        Assert.AreEqual("SUBTOTAL(109,[Z])", table.Field("Z").TotalsRowFormulaA1);
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("Z").TotalsRowFunction);
        Assert.AreEqual("SUM([Z])+SUM([B])", table.Field("B").TotalsRowFormulaA1);
        Assert.AreEqual(12, table.Worksheet.Cell("B5").Value);
    }

    [Test]
    [Issue("230")]
    public void Calculated_column_uses_the_new_name_in_new_rows()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateTable(wb).Worksheet.Range("B2:B4").FormulaA1 = "T[[#This Row],[A]]*2";
            wb.SaveAs(file, validate: true);
        }

        using var loaded = new XLWorkbook(file);
        var table = loaded.Table("T");
        table.Field("A").Name = "Z";
        table.AppendData(new[] { 7 });

        Assert.AreEqual("T[[#This Row],[Z]]*2", table.Worksheet.Cell("B2").FormulaA1);
        Assert.AreEqual("T[[#This Row],[Z]]*2", table.Worksheet.Cell("B5").FormulaA1);
        Assert.AreEqual(14, table.Worksheet.Cell("B5").Value);
    }

    [Test]
    [Issue("230")]
    public void Formulas_stay_at_their_columns_when_two_fields_swap_their_names([Values] bool calculateFirst)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("B2").Value = 100;
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("B").TotalsRowFormulaA1 = "SUM([A])";
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(T[B])";
        if (calculateFirst)
            wb.RecalculateAllFormulas();

        ws.Cell("A1").InsertData(new object[] { ("B", "A") });

        CollectionAssert.AreEqual(new[] { "SUM(T[B])", "SUM(T[A])" }, new[] { ws.Cell("F1").FormulaA1, ws.Cell("F2").FormulaA1 });
        CollectionAssert.AreEqual(new XLCellValue[] { 6, 105 }, new[] { ws.Cell("F1").Value, ws.Cell("F2").Value });
        CollectionAssert.AreEqual(new[] { "SUBTOTAL(109,[B])", "SUM([B])" }, table.Fields.Select(f => f.TotalsRowFormulaA1));
        CollectionAssert.AreEqual(new[] { XLTotalsRowFunction.Sum, XLTotalsRowFunction.Custom }, table.Fields.Select(f => f.TotalsRowFunction));
    }

    [TestCase("SUM(T[[ a]])")]
    [TestCase("SUM(T[[#Data],[ a]] T[#Data])")]
    [TestCase("SUM([1]!T[[ a]] [1]!T[#Data])")]
    [TestCase("ROWS([[ a]])+ROWS([B] [#Data])")]
    [Issue("230")]
    public void Changes_of_the_sheets_keep_the_text_of_structured_references(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Table("T").Field("A").Name = " a";
        var deleted = wb.AddWorksheet("Deleted");
        ws.Cell("B2").FormulaA1 = $"{formula}+S!H1+Deleted!A1";

        ws.Row(1).InsertRowsAbove(1);
        ws.Column(8).InsertColumnsBefore(1);
        Assert.AreEqual($"{formula}+S!I2+Deleted!A1", ws.Cell("B3").FormulaA1);

        ws.Row(1).Delete();
        ws.Cell("H1").Delete(XLShiftDeletedCells.ShiftCellsLeft);
        ws.Name = "New";
        deleted.Delete();
        Assert.AreEqual($"{formula}+New!H1+#REF!", ws.Cell("B2").FormulaA1);
    }

    [TestCase("SUM(T[A] T[#Data])", "SUM(T[New] T[#Data])", 6)]
    [TestCase("SUM(T[[#Data],[A]]  A3:B3)", "SUM(T[[#Data],[New]]  A3:B3)", 1)]
    [TestCase("SUM(A4:B4 T[A] )", "SUM(A4:B4 T[New] )", 2)]
    [Issue("230")]
    public void New_name_keeps_the_intersection_operator(string formula, string expected, double result)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var cell = table.Worksheet.Cell("F1");
        cell.FormulaA1 = formula;

        table.Field("A").Name = "New";

        Assert.AreEqual(expected, cell.FormulaA1);
        Assert.AreEqual((XLCellValue)result, cell.Value);
    }

    [Test]
    [Issue("230")]
    public void Lost_name_keeps_the_intersection_operator()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var cell = table.Worksheet.Cell("F1");
        cell.FormulaA1 = "SUM(T[B] T[#Data])";

        table.Resize("A1:A4");

        Assert.AreEqual("SUM(#REF! T[#Data])", cell.FormulaA1);
    }

    [Test]
    [Issue("230")]
    public void New_name_keeps_the_intersection_operator_before_a_reference_without_a_table()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var cell = table.Worksheet.Cell("B5");
        cell.FormulaA1 = "SUM(A3:B3 [A] )";

        table.Field("A").Name = "New";

        Assert.AreEqual("SUM(A3:B3 [New] )", cell.FormulaA1);
        Assert.AreEqual((XLCellValue)1, cell.Value);
    }

    [Test]
    [Issue("230")]
    public void New_name_does_not_change_a_reference_to_a_table_of_a_different_workbook()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.Worksheet.Cell("F1").FormulaA1 = "SUM(T[A])+SUM([1]!T[[ a]])+SUM([1]!T[A])";

        table.Field("A").Name = "New";

        Assert.AreEqual("SUM(T[New])+SUM([1]!T[[ a]])+SUM([1]!T[A])", table.Worksheet.Cell("F1").FormulaA1);
    }

    [TestCase("a]b", "SUM(T[a']b])")]
    [TestCase("a[b", "SUM(T[a'[b])")]
    [TestCase("#", "SUM(T['#])")]
    [TestCase("a'b", "SUM(T[a''b])")]
    [TestCase(" a", "SUM(T[[ a]])")]
    [TestCase("a ", "SUM(T[[a ]])")]
    [TestCase("a  b", "SUM(T[a  b])")]
    [TestCase("x:y", "SUM(T[[x:y]])")]
    [TestCase(":", "SUM(T[[:]])")]
    [TestCase("\u00A0", "SUM(T[\u00A0])")]
    [TestCase("\n", "SUM(T[\n])")]
    [TestCase("a,b", "SUM(T[a,b])")]
    [TestCase("2024", "SUM(T[2024])")]
    [TestCase("a\nb", "SUM(T[a\nb])")]
    [TestCase("\u017E", "SUM(T[\u017E])")]
    [Issue("230")]
    public void Name_with_special_characters_goes_to_the_formulas_and_back(string name, string expected)
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateTable(wb).Worksheet;
            ws.Cell("F1").FormulaA1 = "SUM(T[A])";
            ws.Cell("A2").FormulaA1 = "ROWS([A])";
            ws.Table("T").Field("A").Name = name;

            Assert.AreEqual(expected, ws.Cell("F1").FormulaA1);
            Assert.AreEqual(6, ws.Cell("F1").Value);
            wb.SaveAs(file, validate: true);
        }

        using var loaded = new XLWorkbook(file);
        var loadedSheet = loaded.Worksheet("S");
        Assert.AreEqual(expected, loadedSheet.Cell("F1").FormulaA1);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(6, loadedSheet.Cell("F1").Value);

        loadedSheet.Table("T").Field(name).Name = "A";
        Assert.AreEqual("SUM(T[A])", loadedSheet.Cell("F1").FormulaA1);
        Assert.AreEqual("ROWS(T[A])", loadedSheet.Cell("A2").FormulaA1);
    }

    [TestCase(" ")]
    [TestCase("  ")]
    [Issue("230")]
    public void Reference_that_cannot_have_the_new_name_becomes_an_error(string name)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var cell = table.Worksheet.Cell("F1").SetFormulaA1("SUM(T[A])");

        table.Field("A").Name = name;

        Assert.AreEqual("SUM(#REF!)", cell.FormulaA1);
        Assert.AreEqual(XLError.CellReference, cell.Value);
    }

    [Test]
    [Issue("230")]
    public void New_result_of_a_header_formula_goes_to_the_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        wb.DefinedNames.Add("name", "T[A]");
        ws.Cell("F2").FormulaA1 = "SUM(name)";
        wb.RecalculateAllFormulas();
        Assert.AreEqual(6, ws.Cell("F1").Value);

        ws.Cell("K1").Value = "Z";
        wb.RecalculateAllFormulas();
        Assert.AreEqual("Z", ws.Table("T").Field(0).Name);
        Assert.False(ws.Cells("F1:F2").Any(cell => cell.NeedsRecalculation));
        Assert.AreEqual(("T[Z]", 6), (wb.DefinedName("name")!.RefersTo, (double)ws.Cell("F2").Value));
        ws.Cell("A2").Value = 4;
        Assert.AreEqual((7, 7), ((double)ws.Cell("F1").Value, (double)ws.Cell("F2").Value));
        ws.Cell("A2").Value = 3;
        Assert.AreEqual("SUM(T[Z])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual(6, ws.Cell("F1").Value);

        ws.Cell("B1").Value = "C";
        Assert.AreEqual("SUM(T[Z])", ws.Cell("F1").FormulaA1);
    }

    [Test]
    [Issue("230")]
    public void New_result_that_a_reference_cannot_have_gives_an_error([Values(" ", "  ")] string result, [Values] bool recalculatesAll)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        wb.DefinedNames.Add("name", "T[A]");
        ws.Cell("F2").FormulaA1 = "SUM(name)";
        ws.Cell("F3").FormulaA1 = "F1+F2";
        wb.RecalculateAllFormulas();

        ws.Cell("K1").Value = result;
        if (recalculatesAll)
            wb.RecalculateAllFormulas();
        else
            _ = ws.Cell("A1").Value;

        Assert.AreEqual("SUM(#REF!)", ws.Cell("F1").FormulaA1);
        Assert.AreEqual("#REF!", wb.DefinedName("name")!.RefersTo);
        Assert.AreEqual(XLError.CellReference, ws.Cell("F3").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("F2").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("F1").Value);
    }

    [TestCase("n", "SUBTOTAL(109,[n])")]
    [TestCase("a b", "SUBTOTAL(109,[a b])")]
    [TestCase("Q1: Sales", "SUBTOTAL(109,[[Q1: Sales]])")]
    [TestCase(" z", "SUBTOTAL(109,[[ z]])")]
    [TestCase("it's [1] #2", "SUBTOTAL(109,[it''s '[1'] '#2])")]
    [Issue("230")]
    public void New_result_of_a_header_formula_goes_to_the_total_and_does_not_change_a_text(string result, string expectedTotal)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("A1").FormulaA1 = $"IF(Z1=1,\"{result}\",\"A\")";
        ws.Cell("F1").FormulaA1 = "SUM(INDIRECT(\"T[A]\"))";
        ws.Cell("F2").FormulaA1 = $"SUM(INDIRECT(\"{expectedTotal[13..^1].Insert(0, "T")}\"))";
        wb.RecalculateAllFormulas();
        Assert.AreEqual((6, XLError.CellReference), ((double)ws.Cell("F1").Value, ws.Cell("F2").Value.GetError()));

        ws.Cell("Z1").Value = 1;
        wb.RecalculateAllFormulas();

        Assert.AreEqual(expectedTotal, ws.Cell("A5").FormulaA1);
        Assert.AreEqual((XLTotalsRowFunction.Sum, 6), (table.Field(result).TotalsRowFunction, (double)ws.Cell("A5").Value));
        Assert.False(ws.Cells("A1:F5").Any(cell => cell.NeedsRecalculation));
        Assert.AreEqual((XLError.CellReference, 6), (ws.Cell("F1").Value.GetError(), (double)ws.Cell("F2").Value));
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("230")]
    public void Copy_of_texts_and_formulas_reads_the_old_names_one_time(bool hasOldFormula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTableWithSums(wb).Worksheet;
        if (hasOldFormula)
            ws.Cell("B1").FormulaA1 = "\"x\"";

        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(T[B])";
        ws.Cell("K1").Value = "Z";
        ws.Cell("L1").FormulaA1 = "\"y\"";
        wb.RecalculateAllFormulas();

        ws.Range("K1:L1").CopyTo(ws.Cell("A1"));
        wb.RecalculateAllFormulas();

        AssertReferences(ws, ("Z", 6), ("y", 60));
    }

    [Test]
    [Issue("230")]
    public void Copy_over_two_header_formulas_reads_the_old_names_one_time()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell("A1").InsertTable(new[] { (1, 10, 100), (2, 20, 200) }, "T");
        for (var i = 1; i <= 3; ++i)
            ws.Cell(i, 6).FormulaA1 = $"SUM(T[Item{i}])";

        ws.Cell("K1").Value = "Z";
        ws.Cell("L1").FormulaA1 = "\"y\"";
        ws.Cell("M1").FormulaA1 = "\"Item1\"";
        wb.RecalculateAllFormulas();

        ws.Range("K1:M1").CopyTo(ws.Cell("A1"));
        wb.RecalculateAllFormulas();

        AssertReferences(ws, ("Z", 3), ("y", 30), ("Item1", 300));
    }

    [TestCase("x", "x", "x2")]
    [TestCase("X", "x", "X2")]
    [TestCase("Column2", null, "Column3")]
    [Issue("230")]
    public void Header_cell_does_not_take_the_name_of_a_header_formula(string result, string copiedText, string expected)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithSums(wb);
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = $"\"{result.ToLowerInvariant().Replace("column", "Column")}\"";
        wb.RecalculateAllFormulas();
        var name = ws.Cell("A1").GetString();
        ws.Cell("F1").FormulaA1 = $"SUM(T[{name}])";
        ws.Cell("F2").FormulaA1 = "SUM(T[B])";
        ws.Cell("K1").Value = copiedText is null ? Blank.Value : result;
        wb.RecalculateAllFormulas();

        if (copiedText is null)
            ws.Cell("B1").Clear(XLClearOptions.Contents);
        else
            ws.Cell("K1").CopyTo(ws.Cell("B1"));

        wb.RecalculateAllFormulas();

        Assert.AreEqual((name, expected), (table.Field(0).Name, table.Field(1).Name));
        Assert.AreEqual(expected, ws.Cell("B1").Value);
        AssertReferences(ws, (name, 6), (expected, 60));
    }

    [TestCase("IF(Z1=1,\"y\",\"x\")", "IF(Z1=1,\"x\",\"y\")", "x", "y", "y", "x")]
    [TestCase("IF(Z1=1,\"y\",\"x\")", "\"x\"", "x", "x2", "y", "x")]
    [TestCase("\"x\"", "IF(Z1=1,\"x\",\"y\")", "x", "y", "x", "x2")]
    [TestCase("IF(Z1=1,\"\",\"x\")", "\"x\"", "x", "x2", "Column1", "x")]
    [Issue("230")]
    public void References_stay_at_their_columns_when_header_formulas_get_new_results(string firstFormula, string secondFormula, string firstName, string secondName, string newFirstName, string newSecondName)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithSums(wb);
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = firstFormula;
        ws.Cell("B1").FormulaA1 = secondFormula;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(T[B])";
        wb.RecalculateAllFormulas();
        AssertReferences(ws, (firstName, 6), (secondName, 60));

        ws.Cell("Z1").Value = 1;
        wb.RecalculateAllFormulas();

        AssertReferences(ws, (newFirstName, 6), (newSecondName, 60));
        Assert.AreEqual((newFirstName, newSecondName), (table.Field(0).Name, table.Field(1).Name));

        ws.Cell("Z1").Value = 0;
        ws.Cell("A2").Value = 11;
        Assert.AreEqual(14, ws.Cell("F1").Value);
        Assert.AreEqual(60, ws.Cell("F2").Value);
        wb.RecalculateAllFormulas();
        AssertReferences(ws, (firstName, 14), (secondName, 60));
    }

    [Test]
    [Issue("230")]
    public void Reference_that_cannot_have_the_new_name_does_not_use_the_next_field_with_the_old_name([Values(" ", "  ")] string name)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithSums(wb);
        var ws = table.Worksheet;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";

        table.Field("A").Name = name;
        table.Field("B").Name = "A";

        Assert.AreEqual("SUM(#REF!)", ws.Cell("F1").FormulaA1);
        Assert.AreEqual(XLError.CellReference, ws.Cell("F1").Value);
    }

    private static readonly TestCaseData[] FieldRemovals =
    [
        Rename("delete of a column", ws => ws.Column("A").Delete()),
        Rename("delete of cells", ws => ws.Range("A1:A4").Delete(XLShiftDeletedCells.ShiftCellsLeft)),
        Rename("delete of the field", ws => ws.Table("T").Field("A").Delete()),
        Rename("resize", ws => ws.Table("T").Resize("B1:B4")),
        Rename("delete without a header row", ws =>
        {
            ws.Table("T").ShowHeaderRow = false;
            ws.Column("A").Delete();
        }),
    ];

    [TestCaseSource(nameof(FieldRemovals))]
    [Issue("230")]
    public void Reference_to_a_removed_field_does_not_use_the_next_field_with_its_name(Action<IXLWorksheet> remove)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithSums(wb);
        var cells = wb.AddWorksheet("O").Range("F1:F2");
        cells.Cell(1, 1).FormulaA1 = "SUM(T[A])";
        cells.Cell(2, 1).FormulaA1 = "SUM(T[B])";
        wb.RecalculateAllFormulas();

        remove(table.Worksheet);
        Assert.AreEqual("SUM(#REF!)", cells.Cell(1, 1).FormulaA1);
        table.Field("B").Name = "A";

        AssertReferences(cells.Worksheet, ("A", 60), 2);
        Assert.AreEqual(XLError.CellReference, cells.Cell(1, 1).Value);
    }

    /// <summary>
    /// The sum of A is 6 and the sum of B is 60.
    /// </summary>
    private static IXLTable CreateTableWithSums(XLWorkbook wb)
    {
        var table = CreateTable(wb);
        for (var row = 2; row <= 4; ++row)
            table.Worksheet.Cell(row, 2).Value = 10 * (row - 1);

        return table;
    }

    /// <summary>
    /// Assert the references in column F and their values.
    /// </summary>
    private static void AssertReferences(IXLWorksheet ws, params (string Name, double Value)[] expected)
    {
        for (var i = 0; i < expected.Length; ++i)
            AssertReferences(ws, expected[i], i + 1);
    }

    private static void AssertReferences(IXLWorksheet ws, (string Name, double Value) expected, int row)
    {
        var cell = ws.Cell(row, 6);
        Assert.AreEqual(($"SUM(T[{expected.Name}])", (XLCellValue)expected.Value), (cell.FormulaA1, cell.Value));
    }

    [Test]
    [Issue("230")]
    public void Text_that_replaces_a_header_formula_goes_to_the_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("A1").FormulaA1 = "\"x\"";
        wb.RecalculateAllFormulas();
        ws.Cell("F1").FormulaA1 = "SUM(T[x])";

        ws.Cell("A1").Value = "Z";

        Assert.AreEqual("SUM(T[Z])", ws.Cell("F1").FormulaA1);
    }

    [TestCase("A5")]
    [TestCase("A3")]
    [Issue("230")]
    public void Rules_of_a_cell_in_the_table_use_the_new_name(string address)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell(address).AddConditionalFormat().WhenIsTrue($"{address}>MAX(T[A])").Fill.SetBackgroundColor(XLColor.Red);
        ws.Cell(address).CreateDataValidation().WholeNumber.Between("MIN(T[A])", "MAX([A])");

        table.Field("A").Name = "Z";

        Assert.AreEqual($"{address}>MAX(T[Z])", ws.ConditionalFormats.Single().Values.Single().Value.Value);
        Assert.AreEqual(("MIN(T[Z])", "MAX([Z])"), (ws.DataValidations.Single().MinValue, ws.DataValidations.Single().MaxValue));
        Assert.AreEqual("SUBTOTAL(109,[Z])", ws.Cell("A5").FormulaA1);
    }

    private static readonly TestCaseData[] HeaderReplacements =
    [
        Rename("value", ws => ws.Cell("A1").Value = "Z"),
        Rename("inserted data", ws => ws.Cell("A1").InsertData(new[] { "Z" })),
        Rename("name", ws => ws.Table("T").Field(0).Name = "Z"),
        Rename("new rich text", ws => ws.Cell("A1").CreateRichText().ClearText().AddText("Z")),
        Rename("changed rich text", ws => ws.Cell("A1").GetRichText().ClearText().AddText("Z")),
        Rename("copied cell", ws => ws.Cell("K1").CopyTo(ws.Cell("A1"))),
        Rename("copied range", ws => ws.Range("K1:K2").CopyTo(ws.Cell("A1"))),
        Rename("copied row", ws => ws.Row(9).CopyTo(ws.Row(1))),
        Rename("transpose", ws => ws.Range("A1:B2").Transpose(XLTransposeOptions.ReplaceCells)),
        Rename("sort", ws => ws.Range("A1:B4").Sort(1, XLSortOrder.Descending)),
        Rename("clear of a cell", ws => ws.Cell("A1").Clear()),
        Rename("clear of cells", ws => ws.Cells("A1").Clear()),
        Rename("clear of a range", ws => ws.Range("A1:A1").Clear()),
    ];

    [TestCaseSource(nameof(HeaderReplacements))]
    [Issue("230")]
    public void Change_of_a_calculated_header_cell_goes_to_the_formulas_without_a_read_of_the_fields(Action<IXLWorksheet> change)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "Z";
        ws.Cell("K2").Value = 3;
        ws.Range("A9:B9").Value = "Z";
        ws.Cell("B9").Value = "B";
        ws.Cell("A1").FormulaA1 = "\"x\"";
        ws.Cell("F2").FormulaA1 = "SUM(T[x])";
        wb.RecalculateAllFormulas();

        change(ws);

        AssertReferenceToField(ws, 0);
    }

    private static readonly TestCaseData[] InsertedHeaderReplacements =
    [
        Rename("value", ws => ws.Cell("B1").Value = "Z"),
        Rename("rich text", ws => ws.Cell("B1").GetRichText().AddText("Z")),
        Rename("copied cell", ws => ws.Cell("K1").CopyTo(ws.Cell("B1"))),
        Rename("copied range", ws => ws.Range("K1:K2").CopyTo(ws.Cell("B1"))),
        Rename("copied cell and copied last cell", ws =>
        {
            ws.Cell("K1").CopyTo(ws.Cell("C1"));
            ws.Cell("K3").CopyTo(ws.Cell("B1"));
        }),
    ];

    [TestCaseSource(nameof(InsertedHeaderReplacements))]
    [Issue("230")]
    public void Change_of_an_inserted_header_cell_goes_to_the_formulas_without_a_read_of_the_fields(Action<IXLWorksheet> change)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Column(2).InsertColumnsBefore(1);
        ws.Range("B2:B4").Value = 5;
        ws.Cell("K1").Value = "Z";
        ws.Cell("K2").Value = 3;
        ws.Cell("K3").Value = "Y";
        ws.Cell("F2").FormulaA1 = "SUM(T[Column2])";

        change(ws);

        AssertReferenceToField(ws, 1);
    }

    private static readonly TestCaseData[] OtherHeaderChanges =
    [
        Rename("copied cell", ws => ws.Cell("K1").CopyTo(ws.Cell("C1"))),
        Rename("formula", ws => ws.Cell("C1").FormulaA1 = "\"Z\""),
        Rename("array formula", ws => ws.Range("C1:C1").FormulaArrayA1 = "\"Z\""),
        Rename("rich text", ws => ws.Cell("C1").CreateRichText().ClearText().AddText("Z")),
        Rename("value", ws => ws.Cell("C1").Value = "Z"),
        Rename("name", ws => ws.Table("T").Field(2).Name = "Z"),
    ];

    [TestCaseSource(nameof(OtherHeaderChanges))]
    [Issue("230")]
    public void Change_of_a_header_cell_keeps_the_name_of_an_empty_header_cell(Action<IXLWorksheet> change)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("B1").Value = "Column2";
        ws.Column(2).InsertColumnsBefore(1);
        ws.Range("B2:B4").Value = 5;
        ws.Cell("K1").Value = "Z";
        ws.Cell("F2").FormulaA1 = "SUM(T[Column3])";

        change(ws);

        wb.RecalculateAllFormulas();
        CollectionAssert.AreEqual(new[] { "A", "Column3", "Z" }, ws.Table("T").Fields.Select(f => f.Name));
        AssertReferenceToField(ws, 1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Shift_of_columns_keeps_the_name_of_an_empty_header_cell(bool isInsert)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("B1").Clear(XLClearOptions.Contents);
        ws.Cell("F10").FormulaA1 = "SUM(T[Column2])";

        if (isInsert)
            ws.Column(2).InsertColumnsBefore(1);
        else
            ws.Column(1).Delete();

        var cell = ws.Cell(isInsert ? "G10" : "E10");
        Assert.AreEqual(("SUM(T[Column2])", (XLCellValue)6), (cell.FormulaA1, cell.Value));
        Assert.AreEqual("Column2", ws.Table("T").Fields.Last().Name);
    }

    [Test]
    [Issue("230")]
    public void Sort_of_columns_moves_the_name_of_an_empty_header_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("A1").Clear(XLClearOptions.Contents);
        ws.Cell("F1").FormulaA1 = "SUM(T[Column1])";
        var sum = ws.Cell("F1").Value;

        ws.Range("A1:B4").SortLeftToRight();

        CollectionAssert.AreEqual(new[] { "B", "Column1" }, ws.Table("T").Fields.Select(f => f.Name));
        Assert.AreEqual(("SUM(T[Column1])", sum), (ws.Cell("F1").FormulaA1, ws.Cell("F1").Value));
    }

    [Test]
    [Issue("230")]
    public void Merge_that_clears_a_calculated_header_cell_goes_to_the_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("B1").FormulaA1 = "\"x\"";
        ws.Cell("F2").FormulaA1 = "SUM(T[x])";
        wb.RecalculateAllFormulas();

        ws.Range("A1:B1").Merge();

        Assert.AreEqual("SUM(T[Column2])", ws.Cell("F2").FormulaA1);
    }

    private static void AssertReferenceToField(IXLWorksheet ws, int index)
    {
        var table = ws.Table("T");
        Assert.AreEqual($"SUM(T[{table.Field(index).Name}])", ws.Cell("F2").FormulaA1);
        Assert.AreEqual(table.DataRange!.Column(index + 1).Cells().Where(cell => cell.Value.IsNumber).Sum(cell => cell.Value.GetNumber()), ws.Cell("F2").Value);
    }

    [TestCase("SUM(T[A])", "SUM(#REF!)")]
    [TestCase("SUM(T[[A]:[B]])", "SUM(#REF!)")]
    [TestCase("SUM(T[B])", "SUM(T[A])")]
    [Issue("230")]
    public void Reference_does_not_move_to_a_different_field_that_gets_the_old_name(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("F1").FormulaA1 = formula;

        ws.Cell("A1").InsertData(new object[] { (" ", "A") });

        Assert.AreEqual(expected, ws.Cell("F1").FormulaA1);
    }

    [TestCase(false)]
    [TestCase(true, Description = "The name must not end with one half of a character that has two UTF-16 code units.")]
    [Issue("230")]
    public void Copy_with_the_longest_text_gives_a_shorter_name(bool hasSurrogatePairs)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        var text = hasSurrogatePairs ? "x" + string.Concat(Enumerable.Repeat("\U0001F600", 16383)) : new string('x', 32767);
        ws.Cell("A1").Value = text;

        ws.Cell("A1").CopyTo(ws.Cell("B1"));

        var expected = text[..(hasSurrogatePairs ? 32765 : 32766)] + "2";
        CollectionAssert.AreEqual(new[] { text, expected }, ws.Table("T").Fields.Select(f => f.Name));
        Assert.AreEqual(expected, ws.Cell("B1").Value);
    }

    [Test]
    [Issue("230")]
    public void Load_does_not_change_a_formula()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateTable(wb).Worksheet;
            ws.Cell("F1").FormulaA1 = "SUM(T[A])";
            wb.SaveAs(file);
        }

        // The table part of the file has a different name than the cell.
        PackageEditor.Edit(file, "xl/tables/table1.xml", xml => xml.Replace("name=\"A\"", "name=\"Z\""));

        using var loaded = new XLWorkbook(file);
        _ = loaded.Table("T").Fields.Count();

        Assert.AreEqual("SUM(T[A])", loaded.Worksheet("S").Cell("F1").FormulaA1);
    }

    [Test]
    [Issue("230")]
    public void Sparkline_uses_the_new_name()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateTable(wb).Worksheet;
            ws.SparklineGroups.Add("F1", "A2:A4");
            ws.SparklineGroups.Add("F2", "B2:B4");
            wb.SaveAs(file);
        }

        // SparklineGroups accepts only a range, but a file can have a different formula.
        PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml => xml.Replace("S!A2:A4", "T[A]"));
        using var loaded = new XLWorkbook(file);

        loaded.Table("T").Field("A").Name = "Z";

        using var saved = PackageEditor.Save(loaded);
        CollectionAssert.AreEquivalent(new[] { "T[Z]", "S!B2:B4" }, ReadSparklineFormulas(saved));
    }

    private static string[] ReadSparklineFormulas(MemoryStream file)
    {
        return PackageEditor.Read(file, "xl/worksheets/sheet1.xml").Descendants().Where(x => x.Name.LocalName == "f" && x.Parent!.Name.LocalName == "sparkline").Select(x => x.Value).ToArray();
    }

    [Test]
    [Issue("230")]
    public void Name_of_the_table_belongs_to_the_first_sheet_that_has_it()
    {
        // Only a file can have two tables with the same name.
        using var file = new MemoryStream();
        using (var newWorkbook = new XLWorkbook())
        {
            CreateTable(newWorkbook).Name = "First";
            CreateTable(newWorkbook, "S2");
            newWorkbook.SaveAs(file);
        }

        PackageEditor.Edit(file, "xl/tables/table1.xml", static xml => xml.Replace("\"First\"", "\"T\""));
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S2");
        var secondTable = ws.Table("T");
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("B4").FormulaA1 = "ROWS([A])";

        secondTable.Field("A").Name = "Z";

        Assert.AreEqual("SUM(T[A])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual("ROWS([Z])", ws.Cell("B4").FormulaA1);
    }

    [Test]
    [Issue("230")]
    public void Unparsable_formula_stays_the_same()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateTable(wb).Worksheet.Cell("F1").FormulaA1 = "SUM(T[A])";
            wb.SaveAs(file);
        }

        PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml => xml.Replace("SUM(T[A])", "SUM(T[A]"));
        using var loaded = new XLWorkbook(file);

        loaded.Table("T").Field("A").Name = "Z";

        Assert.AreEqual("SUM(T[A]", loaded.Worksheet("S").Cell("F1").FormulaA1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Total_without_a_function_has_no_formula(bool isCustom)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        var field = table.Field("A");
        if (isCustom)
            field.TotalsRowFormulaA1 = "1+1";
        else
            field.TotalsRowFunction = XLTotalsRowFunction.Sum;

        field.TotalsRowFunction = XLTotalsRowFunction.None;

        var cell = table.Worksheet.Cell("A5");
        Assert.AreEqual((false, Blank.Value), (cell.HasFormula, cell.Value));
    }

    [Test]
    [Issue("230")]
    public void Total_without_a_function_keeps_its_label()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowLabel = "Total";

        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.None;

        Assert.AreEqual("Total", table.Worksheet.Cell("A5").Value);
        Assert.AreEqual("Total", table.Field("A").TotalsRowLabel);
    }

    [TestCase("'x", "x")]
    [TestCase("''x", "'x")]
    [Issue("230")]
    public void Name_with_a_quote_prefix_is_the_same_in_the_cell_and_the_table(string name, string expected)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.Field("A").Name = name;

        // The write of the header row must not remove a quote again.
        table.ShowHeaderRow = false;
        table.ShowHeaderRow = true;

        Assert.AreEqual((expected, (XLCellValue)expected), (table.Field(0).Name, table.Worksheet.Cell("A1").Value));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        Assert.AreEqual((expected, (XLCellValue)expected), (loaded.Table("T").Field(0).Name, loaded.Worksheet("S").Cell("A1").Value));
    }

    [Test]
    [Issue("230")]
    public void Name_with_only_a_quote_prefix_is_empty()
    {
        using var wb = new XLWorkbook();
        var field = CreateTable(wb).Field("A");

        Assert.Throws<ArgumentException>(() => field.Name = "'");
        Assert.AreEqual("A", field.Name);
    }

    private static readonly TestCaseData[] Copies =
    [
        Copy("cell", ws => ws.Cell("A1").CopyTo(ws.Cell("B1")), "A", "A2"),
        Copy("cell to the left", ws => ws.Cell("B1").CopyTo(ws.Cell("A1")), "B2", "B"),
        Copy("range", ws => ws.Range("A1:A4").CopyTo(ws.Cell("B1")), "A", "A2"),
        Copy("two equal texts", ws =>
        {
            ws.Range("K1:L1").Value = "x";
            ws.Range("K1:L1").CopyTo(ws.Cell("A1"));
        }, "x", "x2"),
        Copy("text with a number and equal text", ws =>
        {
            ws.Cell("A1").Value = "B2";
            ws.Cell("A1").CopyTo(ws.Cell("B1"));
        }, "B2", "B22"),
        Copy("text that is the next number", ws =>
        {
            ws.Cell("C1").InsertData(new object[] { "x" });
            ws.Table("T").Resize("A1:C4");
            ws.Range("K1:L1").Value = "x";
            ws.Cell("M1").Value = "x2";
            ws.Range("K1:M1").CopyTo(ws.Cell("A1"));
        }, "x", "x3", "x2"),
        Copy("number", ws =>
        {
            ws.Cell("A1").Value = 5;
            ws.Cell("K1").Value = 5;
            ws.Cell("K1").CopyTo(ws.Cell("B1"));
        }, "5", "52"),
        Copy("row", ws =>
        {
            ws.Range("A3:B3").Value = "y";
            ws.Row(3).CopyTo(ws.Row(1));
        }, "y", "y2"),
    ];

    private static TestCaseData Copy(string name, Action<IXLWorksheet> copy, params string[] expected) => new TestCaseData(copy, expected).SetArgDisplayNames(name);

    [TestCaseSource(nameof(Copies))]
    [Issue("230")]
    public void Copy_over_a_header_cell_gives_the_field_a_unique_name(Action<IXLWorksheet> copy, string[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;

        copy(ws);

        CollectionAssert.AreEqual(expected, ws.Table("T").Fields.Select(f => f.Name));
        CollectionAssert.AreEqual(expected, ws.Range(1, 1, 1, expected.Length).Cells().Select(c => c.Value.GetText()));
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        CollectionAssert.AreEqual(expected, loaded.Table("T").Fields.Select(f => f.Name));
    }

    [TestCase("A1:B3")]
    [TestCase("A1:C3")]
    [Issue("230")]
    public void Resize_to_fewer_rows_removes_the_old_totals(string newRange)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("A7").Value = "below";
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Field("B").TotalsRowFormulaA1 = "MAX([B])";

        table.Resize(newRange);

        CollectionAssert.AreEqual(new[] { "SUBTOTAL(109,[A])", "MAX([B])" }, table.Fields.Take(2).Select(f => f.TotalsRowFormulaA1));
        Assert.AreEqual((3, 1), (ws.Cell("A3").Value.GetNumber(), ws.Cell("B3").Value.GetNumber()));
        CollectionAssert.AreEqual(new[] { "A3", "B3" }, ws.CellsUsed(c => c.HasFormula).Select(c => c.Address.ToString()));
        Assert.IsTrue(ws.Range("A6:B6").IsEmpty());
        Assert.AreEqual("below", ws.Cell("A9").Value);
    }

    [TestCase("A1:A5")]
    [TestCase("A1:A3")]
    [Issue("230")]
    public void Resize_to_fewer_columns_removes_the_function_of_the_removed_column(string newRange)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFunction = XLTotalsRowFunction.Sum;

        table.Resize(newRange);

        Assert.IsFalse(table.Worksheet.Column(2).CellsUsed(c => c.HasFormula).Any());
    }

    [Test]
    [Issue("230")]
    public void Resize_to_fewer_columns_keeps_the_formula_of_the_user()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFormulaA1 = "1+1";

        table.Resize("A1:A5");

        Assert.AreEqual("1+1", table.Worksheet.Cell("B5").FormulaA1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Table_that_the_sheet_does_not_list_moves_its_hidden_total(bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var table = CreateUnlistedTable(wb, isRemoved);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("B").TotalsRowFormulaA1 = "SUM(B2:B4)+Other!A1";
        table.ShowTotalsRow = false;
        var otherSheet = wb.AddWorksheet("Other");

        ws.Row(1).InsertRowsAbove(1);
        otherSheet.Name = "New";
        table.ShowTotalsRow = true;

        Assert.AreEqual("SUM(B3:B5)+New!A1", table.Field("B").TotalsRowFormulaA1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("230")]
    public void Table_that_the_sheet_does_not_list_moves_its_fields_without_a_header_row(bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var table = CreateUnlistedTable(wb, isRemoved);
        table.ShowHeaderRow = false;

        table.Worksheet.Column(1).Delete();

        CollectionAssert.AreEqual(new[] { "B" }, table.Fields.Select(f => f.Name));
    }

    [Test]
    [Issue("230")]
    public void New_row_keeps_a_quote_at_the_start_of_the_text_of_an_extra_column([Values(4, 32766)] int length)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var text = "'" + new string('x', length);
        ((XLCell)table.Worksheet.Cell("B4")).SetContent(text, setTableHeader: true, checkMergedRanges: true);

        table.AppendData(new[] { new object[] { 1 } }, propagateExtraColumns: true);

        Assert.AreEqual((text, text), (table.Worksheet.Cell("B4").GetText(), table.Worksheet.Cell("B5").GetText()));
    }

    [Test]
    [Issue("230")]
    public void Column_of_a_field_stays_in_the_table_after_an_error_of_a_delete_of_a_part_of_its_cells()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("B").TotalsRowLabel = "label";
        Assert.AreEqual("B1:B5", table.Field(1).Column.RangeAddress.ToString());

        Assert.Throws<InvalidOperationException>(() => ws.Range("B2:B2").Delete(XLShiftDeletedCells.ShiftCellsUp));
        Assert.AreEqual("B1:B5", table.Field(1).Column.RangeAddress.ToString());
        Assert.Throws<InvalidOperationException>(() => ws.Range("B1:B4").Delete(XLShiftDeletedCells.ShiftCellsLeft));
        Assert.AreEqual("B1:B5", table.Field(1).Column.RangeAddress.ToString());
        Assert.DoesNotThrow(() => wb.SaveAs(new MemoryStream()));
    }

    [Test]
    [Issue("230")]
    public void Copy_of_the_longest_header_text_with_a_quote_gives_a_unique_name()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        var text = "'" + new string('x', 32766);
        ((XLCell)ws.Cell("A1")).SetContent(text, setTableHeader: true, checkMergedRanges: true);

        ws.Cell("A1").CopyTo(ws.Cell("B1"));

        var expected = text[..^1] + "2";
        Assert.AreEqual((expected, expected, text), (ws.Cell("B1").GetText(), table.Field(1).Name, table.Field(0).Name));
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("230")]
    public void Empty_value_gives_a_field_a_new_name_also_beside_a_header_formula(bool hasFormula)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("K1").FormulaA1 = "SUM(T[A])";
        if (hasFormula)
            ws.Cell("B1").FormulaA1 = "\"x\"&1";

        wb.RecalculateAllFormulas();
        ws.Cell("A1").Value = "";

        Assert.AreEqual(("Column1", "Column1"), (table.Field(0).Name, ws.Cell("A1").GetText()));
        Assert.AreEqual(("SUM(T[Column1])", (XLCellValue)6), (ws.Cell("K1").FormulaA1, ws.Cell("K1").Value));
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("230")]
    public void Formulas_follow_new_names_of_the_fields_of_a_removed_table(bool isTotalsRowHidden)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("B").TotalsRowFormulaA1 = "MAX([A])+MAX(T[B])";
        table.SetShowTotalsRow(!isTotalsRowHidden);
        ws.Cell("K1").FormulaA1 = "SUM(T[A])";
        ws.Cell("K2").FormulaA1 = "SUM(T[B])";
        wb.DefinedNames.Add("Name", "SUM(T[A])");
        wb.RecalculateAllFormulas();

        // The two fields exchange their names.
        ws.Tables.Remove("T");
        table.Field(0).Name = "x";
        table.Field(1).Name = "A";
        table.Field(0).Name = "B";
        ws.Tables.Add(table);
        table.SetShowTotalsRow();

        Assert.AreEqual(("SUM(T[B])", (XLCellValue)6), (ws.Cell("K1").FormulaA1, ws.Cell("K1").Value));
        Assert.AreEqual(("SUM(T[A])", (XLCellValue)6), (ws.Cell("K2").FormulaA1, ws.Cell("K2").Value));
        Assert.AreEqual("SUM(T[B])", wb.DefinedName("Name")!.RefersTo);
        Assert.AreEqual(("MAX([B])+MAX(T[A])", (XLCellValue)6), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
    }

    [Test]
    [Issue("230")]
    public void Formulas_lose_the_reference_to_a_field_that_a_removed_table_loses()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("K1").FormulaA1 = "SUM(T[A])+SUM(T[B])";

        ws.Tables.Remove("T");
        table.Resize("A1:A4");
        ws.Cell("B1").Value = "Other";
        table.Resize("A1:B4");
        table.Field(1).Name = "B";
        ws.Tables.Add(table);

        Assert.AreEqual(("SUM(T[A])+SUM(#REF!)", (XLCellValue)XLError.CellReference), (ws.Cell("K1").FormulaA1, ws.Cell("K1").Value));
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("230")]
    public void Formula_that_replaces_a_function_of_a_removed_table_gets_the_new_name(bool isHeaderCellChanged)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Tables.Remove("T");
        ws.Cell("B5").FormulaA1 = "MAX([A])";

        if (isHeaderCellChanged)
            ws.Cell("A1").Value = "New";
        else
            table.Field(0).Name = "New";

        ws.Tables.Add(table);

        Assert.AreEqual(("MAX([New])", (XLCellValue)3), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
        Assert.AreEqual(XLTotalsRowFunction.Custom, table.Field(1).TotalsRowFunction);
    }

    [TestCase("name")]
    [TestCase("cells")]
    [TestCase("object")]
    [Issue("230")]
    public void New_name_in_a_removed_table_does_not_change_the_references_to_a_different_table(string other)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Tables.Remove("T");
        var otherTable = other switch
        {
            // The new table has the name of the removed table.
            "name" => ws.Cell("E1").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2) }).CreateTable("T"),
            "cells" => ws.Range("A1:B3").CreateTable("Other"),
            _ => ws.Range("A1:B3").AsTable("Other"),
        };
        var cellInOtherTable = ws.Cell(3, otherTable.RangeAddress.FirstAddress.ColumnNumber + 1);
        cellInOtherTable.FormulaA1 = "[@A]";
        ws.Cell("K1").FormulaA1 = $"SUM({otherTable.Name}[A])";

        (other == "object" ? otherTable : table).Field(0).Name = "New";

        Assert.AreEqual(($"SUM({otherTable.Name}[A])", "[[#This Row],[A]]"), (ws.Cell("K1").FormulaA1, cellInOtherTable.FormulaA1));
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("230")]
    public void Formula_finds_the_new_names_after_the_delete_of_the_header_row(bool hasTotal)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var table = ws.Cell("A1").InsertData(new object[] { ("N1", "N2"), ("A", "B"), (1, 2), (4, 5) }).CreateTable("T");
        table.ShowTotalsRow = hasTotal;
        if (hasTotal)
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;

        ws.Cell("H9").FormulaA1 = "SUM(T[B])";
        ws.Cell("I9").FormulaA1 = "SUM(T[N2])";
        wb.RecalculateAllFormulas();
        Assert.AreEqual((XLCellValue)XLError.CellReference, ws.Cell("H9").Value);

        // The row with the texts A and B becomes the header row.
        ws.Row(1).Delete();
        wb.RecalculateAllFormulas();

        Assert.AreEqual(((XLCellValue)7, (XLCellValue)7), (ws.Cell("H8").Value, ws.Cell("I8").Value));
        CollectionAssert.AreEqual(new[] { "A", "B" }, table.Fields.Select(field => field.Name));
        Assert.AreEqual(("SUM(T[B])", "SUM(T[B])"), (ws.Cell("H8").FormulaA1, ws.Cell("I8").FormulaA1));
    }

    /// <summary>
    /// The deleted row and the next row have the name <c>N2</c> in different columns.
    /// </summary>
    [Test]
    [Issue("230")]
    public void New_formula_uses_the_names_after_the_delete_of_the_header_row([Values] bool isCalculated)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell("A1").InsertData(new object[] { ("N1", "N2"), ("N2", "X"), (1, 2), (4, 5) }).CreateTable("T");
        ws.Cell("H9").FormulaA1 = "SUM(T[N2])";

        ws.Row(1).Delete();
        Assert.AreEqual("SUM(T[X])", ws.Cell("H8").FormulaA1);
        ws.Cell("I8").FormulaA1 = "SUM(T[N2])";
        if (isCalculated)
            Assert.AreEqual(((XLCellValue)7, (XLCellValue)5), (ws.Cell("H8").Value, ws.Cell("I8").Value));

        using var ms = new MemoryStream();
        wb.SaveAs(ms);

        Assert.AreEqual(("SUM(T[X])", "SUM(T[N2])"), (ws.Cell("H8").FormulaA1, ws.Cell("I8").FormulaA1));
        Assert.AreEqual(((XLCellValue)7, (XLCellValue)5), (ws.Cell("H8").Value, ws.Cell("I8").Value));
    }

    private static IXLTable CreateUnlistedTable(XLWorkbook wb, bool isRemoved)
    {
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Tables.Remove("T");
        return isRemoved ? table : ws.Range("A1:B4").AsTable("Unlisted");
    }

    private static IXLTable CreateTable(XLWorkbook wb, string sheetName = "S")
    {
        return wb.AddWorksheet(sheetName).Cell("A1").InsertData(new object[] { ("A", "B"), (3, 1), (1, 2), (2, 3) }).CreateTable("T");
    }
}
