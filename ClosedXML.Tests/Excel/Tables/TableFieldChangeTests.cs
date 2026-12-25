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
    [TestCase("SUM( t[a] )", "SUM( t[Z])")]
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

    [TestCase("a]b", "SUM(T[a']b])")]
    [TestCase("a[b", "SUM(T[a'[b])")]
    [TestCase("#", "SUM(T['#])")]
    [TestCase("a'b", "SUM(T[a''b])")]
    [TestCase(" a", "SUM(T[[ a]])")]
    [TestCase("a ", "SUM(T[[a ]])")]
    [TestCase("a  b", "SUM(T[a  b])")]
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
        Assert.AreEqual("ROWS([A])", loadedSheet.Cell("A2").FormulaA1);
    }

    [TestCase("A:B")]
    [TestCase(" ")]
    [Issue("230")]
    public void Formula_keeps_the_old_name_when_a_reference_cannot_have_the_new_name(string name)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var cell = table.Worksheet.Cell("F1").SetFormulaA1("SUM(T[A])");

        table.Field("A").Name = name;

        Assert.AreEqual("SUM(T[A])", cell.FormulaA1);
        Assert.AreEqual(XLError.CellReference, cell.Value);
    }

    [Test]
    [Issue("230")]
    public void Calculated_header_text_does_not_change_the_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTable(wb).Worksheet;
        ws.Cell("K1").Value = "A";
        ws.Cell("A1").FormulaA1 = "K1";
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        wb.RecalculateAllFormulas();
        Assert.AreEqual(6, ws.Cell("F1").Value);

        ws.Cell("K1").Value = "Z";
        wb.RecalculateAllFormulas();
        Assert.AreEqual("Z", ws.Table("T").Field(0).Name);
        Assert.AreEqual("SUM(T[A])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual(XLError.CellReference, ws.Cell("F1").Value);

        // A write of a different header cell does not put the result in the formulas.
        ws.Cell("B1").Value = "C";
        Assert.AreEqual("SUM(T[A])", ws.Cell("F1").FormulaA1);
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

        ws.Cell("A1").InsertData(new object[] { ("x:y", "A") });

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
        using var wb = new XLWorkbook();
        CreateTable(wb);
        var secondTable = CreateTable(wb, "S2");
        var ws = secondTable.Worksheet;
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
