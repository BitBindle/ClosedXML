using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Excel requires that the name of each table column in the file is the text of its header cell.
/// </summary>
[TestFixture]
internal class TableHeaderNameTests
{
    [TestCase("A1:C3", XLTransposeOptions.MoveCells, "A1:C4", "a,x,u")]
    [TestCase("A1:C3", XLTransposeOptions.ReplaceCells, "A1:C4", "a,x,u")]
    [TestCase("A1:B2", XLTransposeOptions.MoveCells, "A1:C4", "a,x,c")]
    [TestCase("B1:C2", XLTransposeOptions.ReplaceCells, "A1:C4", "a,b,2")]
    [TestCase("A1:C2", XLTransposeOptions.MoveCells, "A1:C5", "a,x,Column3")]
    [TestCase("A1:B4", XLTransposeOptions.ReplaceCells, "A1:C2", "a,x,u")]
    [TestCase("A2:C4", XLTransposeOptions.MoveCells, "A1:C4", "a,b,c")]
    [TestCase("E1:F3", XLTransposeOptions.MoveCells, "A1:C4", "a,b,c")]
    [Issue("285")]
    public void Transpose_of_header_cells_changes_the_field_names(string range, XLTransposeOptions option, string tableRange, string names)
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        var table = ws.Table("Data");
        var ids = table.Fields.Cast<XLTableField>().Select(field => field.Id).ToList();

        ws.Range(range).Transpose(option);

        Assert.AreEqual(tableRange, table.RangeAddress.ToString());
        Assert.AreEqual(names, GetNames(table));
        CollectionAssert.AreEqual(ids, table.Fields.Cast<XLTableField>().Select(field => field.Id));
        AssertSavedNames(wb, names);
    }

    [TestCase(XLTransposeOptions.MoveCells)]
    [TestCase(XLTransposeOptions.ReplaceCells)]
    [Issue("285")]
    public void Transpose_of_table_changes_the_field_names(XLTransposeOptions option)
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb).Table("Data");

        table.Transpose(option);

        Assert.AreEqual("A1:D3", table.RangeAddress.ToString());
        Assert.AreEqual("a,x,u,p", GetNames(table));
        AssertSavedNames(wb, "a,x,u,p");
    }

    [Test]
    [Issue("285")]
    public void Transpose_changes_the_structured_references_to_the_new_names()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("H1").FormulaA1 = "SUM(Data[b])";
        ws.Cell("H2").FormulaA1 = "SUM(Data[x])";
        Assert.AreEqual(9, ws.Cell("H1").Value);
        Assert.AreEqual(XLError.CellReference, ws.Cell("H2").Value);

        ws.Range("A1:B2").Transpose(XLTransposeOptions.MoveCells);

        Assert.AreEqual("a,x,c", GetNames(ws.Table("Data")));
        Assert.AreEqual(9, ws.Cell("H2").Value);
    }

    [TestCase("A1:C3", XLTransposeOptions.MoveCells)]
    [TestCase("A1:C3", XLTransposeOptions.ReplaceCells)]
    [TestCase("A1:B3", XLTransposeOptions.MoveCells)]
    [TestCase("A1:B4", XLTransposeOptions.ReplaceCells)]
    [Issue("285")]
    public void Transpose_that_repeats_a_field_name_throws_before_a_change(string range, XLTransposeOptions option)
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("A2").Value = "C";
        ws.Cell("A3").Value = "c";
        ws.Cell("E2").Value = "beside";
        ws.Cell("A8").Value = "below";
        var table = ws.Table("Data");
        var cells = GetCells(ws);

        var exception = Assert.Throws<ArgumentException>(() => ws.Range(range).Transpose(option));

        StringAssert.Contains("more than one field name 'c'", exception.Message);
        Assert.AreEqual("A1:C4", table.RangeAddress.ToString());
        Assert.AreEqual("a,b,c", GetNames(table));
        CollectionAssert.AreEqual(cells, GetCells(ws));
        AssertSavedNames(wb, "a,b,c");
    }

    [Test]
    [Issue("285")]
    public void Transpose_that_moves_an_equal_text_below_the_range_to_the_header_row_throws_before_a_change()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("C6").Value = "k";
        ws.Cell("D6").Value = "m";
        ws.Range("C6:D7").CreateTable("Data");
        ws.Cell("D8").Value = "k";
        var cells = GetCells(ws);

        // The new range has the rows 4 and 5. The delete of the rows 6 and 7 moves the cell D8 to D6, and the table stays.
        Assert.Throws<ArgumentException>(() => ws.Range("D4:E7").Transpose(XLTransposeOptions.MoveCells));

        CollectionAssert.AreEqual(cells, GetCells(ws));
        AssertSavedNames(wb, "k,m");
    }

    [TestCase("\"n\"", "n")]
    [TestCase("1+4", "5")]
    [TestCase("1/0", "#DIV/0!")]
    [TestCase("\"\"", "Column2")]
    [TestCase("Z99", "0")]
    [TestCase("A1", "a2")]
    [TestCase("\"C\"", "C2")]
    [Issue("256")]
    public void Field_name_is_the_text_of_the_formula_result(string formula, string name)
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = formula;
        _ = ws.Cell("B1").Value;

        Assert.AreEqual($"a,{name},c", GetNames(ws.Table("Data")));
        Assert.AreEqual(formula, ws.Cell("B1").FormulaA1);
        AssertSavedNames(wb, $"a,{name},c");
    }

    [Test]
    [Issue("256")]
    public void Equal_formula_results_get_different_names()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Range("A1:C1").FormulaA1 = "\"n\"";
        wb.RecalculateAllFormulas();

        Assert.AreEqual("n,n2,n3", GetNames(ws.Table("Data")));
        AssertSavedNames(wb, "n,n2,n3");
    }

    [Test]
    [Issue("256")]
    public void Formula_result_does_not_get_the_name_of_a_later_constant()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("C1").Value = "a2";
        ws.Cell("B1").FormulaA1 = "A1";
        _ = ws.Cell("B1").Value;

        Assert.AreEqual("a,a3,a2", GetNames(ws.Table("Data")));
        AssertSavedNames(wb, "a,a3,a2");
    }

    [Test]
    [Issue("256")]
    public void Field_name_follows_the_formula_of_the_header_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "First";
        ws.Cell("D1").Value = "Second";
        ws.Cell("B1").FormulaA1 = "D1";
        ws.Cell("B2").Value = 2;
        ws.Cell("F1").FormulaA1 = "SUM(Data[Second])";
        wb.RecalculateAllFormulas();
        var table = ws.Range("A1:B2").CreateTable("Data");
        Assert.AreEqual(2, table.Fields.Count());
        Assert.AreEqual(2, ws.Cell("F1").Value);

        ws.Cell("D1").Value = "Other";
        wb.RecalculateAllFormulas();

        Assert.AreEqual("Other", ws.Cell("B1").Value);
        Assert.AreEqual("First,Other", GetNames(table));
        Assert.AreEqual("Other", table.Field(1).Name);
        Assert.AreEqual(1, table.Field("Other").Index);
        Assert.AreEqual(2, ws.Cell("F1").Value);
        using (var loaded = new XLWorkbook(AssertSavedNames(wb, "First,Other")))
        {
            Assert.AreEqual("SUM(Data[Other])", loaded.Worksheet(1).Cell("F1").FormulaA1);
            Assert.AreEqual(2, loaded.Worksheet(1).Cell("F1").Value);
            Assert.IsFalse(loaded.Worksheet(1).Cell("B1").HasFormula);
        }

        // The workbook keeps the formula, and the next save has its new result.
        Assert.AreEqual("D1", ws.Cell("B1").FormulaA1);
        ws.Cell("D1").Value = "Second";
        AssertSavedNames(wb, "First,Second");
        Assert.AreEqual(2, ws.Cell("F1").Value);
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("256")]
    public void Save_calculates_a_changed_formula_of_a_header_cell(bool evaluateFormulas)
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("H1").Value = "n";
        ws.Cell("B1").FormulaA1 = "H1";
        ws.Cell("H2").FormulaA1 = "1+1";

        // A read of the names does not calculate.
        Assert.AreEqual("a,b,c", GetNames(ws.Table("Data")));

        using var file = new MemoryStream();
        wb.SaveAs(file, new SaveOptions { ValidatePackage = true, EvaluateFormulasBeforeSaving = evaluateFormulas, GenerateCalculationChain = true });

        AssertNamesInFile(file, "a,n,c");
        using var document = SpreadsheetDocument.Open(file, false);
        var chain = document.WorkbookPart!.CalculationChainPart!.CalculationChain!.Elements<CalculationCell>();
        CollectionAssert.AreEqual(new[] { "H2" }, chain.Select(cell => cell.CellReference!.Value));
    }

    [Test]
    [Issue("256")]
    public void Save_uses_the_old_text_if_the_calculation_of_the_header_cell_fails()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = "B1&\"x\"";

        AssertSavedNames(wb, "a,b,c");
        Assert.AreEqual("B1&\"x\"", ws.Cell("B1").FormulaA1);
    }

    [Test]
    [Issue("256")]
    public void Field_name_follows_an_array_formula_and_a_dynamic_formula()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("H1").Value = "n";
        ws.Cell("H2").Value = "m";
        ws.Range("A1:A1").FormulaArrayA1 = "H1";
        ws.Cell("B1").SetDynamicFormulaA1("H2");
        wb.RecalculateAllFormulas();

        Assert.AreEqual("n,m,c", GetNames(ws.Table("Data")));
        AssertSavedNames(wb, "n,m,c");
    }

    [Test]
    [Issue("256")]
    public void Names_replace_an_array_formula_if_the_file_can_not_have_its_results()
    {
        // The array formula also has cells below the header row. So the file can't have only the texts of the header cells.
        using var original = new XLWorkbook();
        AddTable(original);
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "xl/worksheets/sheet1.xml", xml =>
        {
            foreach (var (cell, content) in new[] { ("A1", "<x:f t=\"array\" ref=\"A1:C2\">{1,2,3}</x:f><x:v>1</x:v>"), ("B1", "<x:v>2</x:v>"), ("C1", "<x:v>3</x:v>"), ("B2", "<x:v>2</x:v>") })
                xml = Regex.Replace(xml, $"<x:c r=\"{cell}\"[^>]*>.*?</x:c>", $"<x:c r=\"{cell}\">{content}</x:c>", RegexOptions.Singleline);

            return xml;
        });
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        AssertSavedNames(wb, "1,2,3");
        Assert.IsFalse(ws.Range("A1:C2").Cells().Any(cell => cell.HasFormula));
        Assert.AreEqual("2", ws.Cell("B1").Value);
        Assert.AreEqual(2, ws.Cell("B2").Value);
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_calculates_an_array_formula_of_the_header_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("E1").InsertData(new object[] { ("a", "b", "c") });
        ws.Range("A1:C1").FormulaArrayA1 = "E1:G1";
        wb.RecalculateAllFormulas();
        var table = ws.Range("A1:C4").AsTable();
        Assert.AreEqual(0, table.Field("a").Index);

        ws.Cell("E1").Value = "b";
        ws.Cell("F1").Value = "n";

        Assert.AreEqual(0, table.Field("b").Index);
        Assert.AreEqual(1, table.Field("n").Index);
        Assert.Throws<ArgumentOutOfRangeException>(() => table.Field("a"));
        Assert.IsTrue(ws.Cell("A1").HasArrayFormula);
    }

    [TestCase("search")]
    [TestCase("count and search")]
    [TestCase("save")]
    [TestCase("count and save")]
    [TestCase("hide")]
    [Issue("256")]
    public void Name_does_not_replace_an_array_formula_before_its_calculation(string operation)
    {
        // The result is a number, so the text of the name replaces the formula.
        using var original = new XLWorkbook();
        AddTable(original).Cell("H1").Value = 5;
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "xl/worksheets/sheet1.xml", xml =>
        {
            foreach (var (cell, content) in new[] { ("B1", "<x:f t=\"array\" ref=\"B1:B2\">H1</x:f><x:v>5</x:v>"), ("B2", "<x:v>5</x:v>") })
                xml = Regex.Replace(xml, $"<x:c r=\"{cell}\"[^>]*>.*?</x:c>", $"<x:c r=\"{cell}\">{content}</x:c>", RegexOptions.Singleline);

            return xml;
        });
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("Data");
        ws.Cell("H1").Value = 7;

        if (operation.StartsWith("count", StringComparison.Ordinal))
            Assert.AreEqual(3, table.Fields.Count());

        if (operation == "hide")
            table.ShowHeaderRow = false;
        else if (operation.EndsWith("search", StringComparison.Ordinal))
            Assert.AreEqual(1, table.Field("7").Index);
        else
            AssertSavedNames(wb, "a,7,c");

        Assert.AreEqual("a,7,c", GetNames(table));
        Assert.AreEqual(7, ws.Cell("B2").Value);
    }

    [TestCase("\"b\"", "b")]
    [TestCase("7", "7")]
    [Issue("256")]
    public void Hide_of_the_header_row_replaces_an_array_formula_with_cells_below_it(string formula, string name)
    {
        using var original = new XLWorkbook();
        AddTable(original);
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "xl/worksheets/sheet1.xml", xml =>
            Regex.Replace(xml, "<x:c r=\"B1\"[^>]*>.*?</x:c>", $"<x:c r=\"B1\"><x:f t=\"array\" ref=\"B1:B2\">{formula}</x:f></x:c>", RegexOptions.Singleline));
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Table("Data");
        ws.Cell("B1").InvalidateFormula();

        table.ShowHeaderRow = false;

        Assert.AreEqual($"a,{name},c", GetNames(table));
        Assert.IsFalse(ws.Cell("B2").HasFormula);
        Assert.AreEqual(name, ws.Cell("B2").Value.ToString());
        Assert.IsTrue(ws.Cell("B1").IsEmpty());
    }

    [Test]
    [Issue("256")]
    public void Name_replaces_a_formula_with_an_equal_last_result()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("H1").Value = "first";
        ws.Cell("B1").FormulaA1 = "H1";
        var field = ws.Table("Data").Field(1);
        Assert.AreEqual("b", field.Name);

        field.Name = "b";

        Assert.IsFalse(ws.Cell("B1").HasFormula);
        Assert.AreEqual("b", ws.Cell("B1").Value);
        AssertSavedNames(wb, "a,b,c");
    }

    [Test]
    [Issue("256")]
    public void Field_keeps_the_last_result_after_the_removal_of_the_formula()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = "\"n\"";
        _ = ws.Cell("B1").Value;
        ws.Cell("B1").FormulaA1 = null;

        Assert.AreEqual("a,n,c", GetNames(ws.Table("Data")));
        AssertSavedNames(wb, "a,n,c");
    }

    [Test]
    [Issue("256")]
    public void Total_function_uses_its_column_after_a_new_result_of_the_header_formula()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        var table = ws.Table("Data");
        table.ShowTotalsRow = true;
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("H1").Value = "n";
        ws.Cell("B1").FormulaA1 = "H1";
        Assert.AreEqual("n", ws.Cell("B1").Value);
        Assert.AreEqual(9, ws.Cell("B5").Value);

        ws.Cell("H1").Value = "m";
        ws.Cell("B2").Value = 10;
        Assert.AreEqual("m", ws.Cell("B1").Value);
        Assert.AreEqual(17, ws.Cell("B5").Value);

        using var file = AssertSavedNames(wb, "a,m,c");
        StringAssert.Contains(">SUBTOTAL(109,[m])<", PackageEditor.Read(file, "xl/worksheets/sheet1.xml").ToString());
        using var loaded = new XLWorkbook(file);
        var loadedTable = loaded.Table("Data");
        Assert.AreEqual(XLTotalsRowFunction.Sum, loadedTable.Field("m").TotalsRowFunction);
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(17, loaded.Worksheet(1).Cell("B5").Value);
    }

    [Test]
    [Issue("256")]
    public void Name_of_the_field_replaces_the_formula_of_the_header_cell()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = "\"n\"";
        _ = ws.Cell("B1").Value;

        ws.Table("Data").Field("n").Name = "m";

        Assert.IsFalse(ws.Cell("B1").HasFormula);
        Assert.AreEqual("m", ws.Cell("B1").Value);
        AssertSavedNames(wb, "a,m,c");
    }

    [Test]
    [Issue("256")]
    public void Rich_text_changes_the_name_of_a_field_beside_an_equal_formula_result()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = "A1";
        _ = ws.Cell("B1").Value;
        var table = ws.Table("Data");
        var field = table.Field("c");

        ws.Cell("C1").CreateRichText().AddText("d").SetBold();

        Assert.AreEqual("a,a2,cd", GetNames(table));
        Assert.AreSame(field, table.Field("cd"));
        var exception = Assert.Throws<ArgumentException>(() => ws.Cell("C1").GetRichText().ClearText().AddText("a2"));
        StringAssert.Contains("a2", exception.Message);
        Assert.AreEqual("A1", ws.Cell("B1").FormulaA1);
        ws.Cell("C1").Value = "d";
        AssertSavedNames(wb, "a,a2,d");
    }

    [Test]
    [Issue("256")]
    public void Rich_text_replaces_the_formula_of_the_header_cell()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = "\"m\"";
        _ = ws.Cell("B1").Value;

        ws.Cell("B1").CreateRichText().ClearText().AddText("n").SetBold();

        Assert.IsFalse(ws.Cell("B1").HasFormula);
        Assert.IsTrue(ws.Cell("B1").HasRichText);
        AssertSavedNames(wb, "a,n,c");
    }

    [Test]
    [Issue("256")]
    public void Header_formula_can_use_the_total_of_its_column()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        var table = ws.Table("Data");
        table.ShowTotalsRow = true;
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("B1").FormulaA1 = "\"Sum \"&B5";
        Assert.AreEqual("Sum 9", ws.Cell("B1").Value);

        ws.Cell("B2").Value = 10;

        Assert.AreEqual("Sum 17", ws.Cell("B1").Value);
        Assert.AreEqual("a,Sum 17,c", GetNames(table));
        using var loaded = new XLWorkbook(AssertSavedNames(wb, "a,Sum 17,c"));
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(17, loaded.Worksheet(1).Cell("B5").Value);
    }

    [Test]
    [Issue("256")]
    public void Failed_save_keeps_the_formula_of_the_header_cell()
    {
        using var wb = new XLWorkbook();
        var ws = AddTable(wb);
        ws.Cell("B1").FormulaA1 = "\"n\"";
        var failing = wb.AddWorksheet("Failing");
        failing.Cell("A1").InsertData(new[] { "h", "1" });
        failing.Range("A1:A2").CreateTable();
        failing.Row(2).Delete();
        Assert.Throws<EmptyTableException>(() => PackageEditor.Save(wb));

        failing.Delete();
        Assert.AreEqual("\"n\"", ws.Cell("B1").FormulaA1);
        AssertSavedNames(wb, "a,n,c");
    }

    [Test]
    [Issue("256")]
    public void Copy_of_a_table_over_a_table_throws_before_a_change()
    {
        using var wb = new XLWorkbook();
        var table = AddTable(wb).Table("Data");
        var target = wb.AddWorksheet("Target");
        target.Cell("A1").InsertData(new object[] { new object[] { "C", "D" }, new object[] { 3, 4 } });
        target.Range("A1:B2").CreateTable("Other");
        var cells = GetCells(target);

        Assert.Throws<InvalidOperationException>(() => table.CopyTo(target));

        CollectionAssert.AreEqual(cells, GetCells(target));
        Assert.AreEqual("C,D", GetNames(target.Table("Other")));
    }

    /// <summary>
    /// Adds the table <c>Data</c> in <c>A1:C4</c> with the fields <c>a</c>, <c>b</c> and <c>c</c>.
    /// </summary>
    private static IXLWorksheet AddTable(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[]
        {
            new object[] { "a", "b", "c" },
            new object[] { "x", 2, "y" },
            new object[] { "u", 3, "w" },
            new object[] { "p", 4, "q" }
        });
        Assert.AreEqual("a,b,c", GetNames(ws.Range("A1:C4").CreateTable("Data")));
        return ws;
    }

    private static string GetNames(IXLTable table) => string.Join(",", table.Fields.Select(field => field.Name));

    private static List<string> GetCells(IXLWorksheet ws) => ws.CellsUsed().Select(cell => $"{cell.Address}={cell.Value}").ToList();

    /// <summary>
    /// Save the workbook and check the names of the table <c>Data</c> in the file and after a load.
    /// </summary>
    private static MemoryStream AssertSavedNames(XLWorkbook wb, string names)
    {
        var file = new MemoryStream();
        wb.SaveAs(file, validate: true);
        AssertNamesInFile(file, names);
        using var loaded = new XLWorkbook(file);
        Assert.AreEqual(names, GetNames(loaded.Table("Data")));
        return file;
    }

    /// <summary>
    /// Check that the column names are the shared strings of the header cells, and that these cells have no formula.
    /// </summary>
    private static void AssertNamesInFile(MemoryStream file, string names)
    {
        file.Position = 0;
        using var document = SpreadsheetDocument.Open(file, false);
        var workbookPart = document.WorkbookPart!;
        var texts = workbookPart.SharedStringTablePart!.SharedStringTable!.Elements<SharedStringItem>().Select(item => item.InnerText).ToList();
        var sheetPart = workbookPart.WorksheetParts.Single(part => part.TableDefinitionParts.Any(IsData));
        var table = sheetPart.TableDefinitionParts.Single(IsData).Table!;
        Assert.AreEqual(names, string.Join(",", table.TableColumns!.Elements<TableColumn>().Select(column => column.Name!.Value)));

        using var wb = new XLWorkbook();
        var headerRow = wb.AddWorksheet().Range(table.Reference!.Value!).FirstRow();
        var cells = sheetPart.Worksheet!.Descendants<Cell>().ToDictionary(cell => cell.CellReference!.Value!);
        var headerCells = headerRow.Cells().Select(cell => cells[cell.Address.ToString()!]).ToList();
        Assert.IsTrue(headerCells.All(cell => cell.CellFormula is null && cell.CellMetaIndex is null && cell.DataType!.Value == CellValues.SharedString));
        Assert.AreEqual(names, string.Join(",", headerCells.Select(cell => texts[int.Parse(cell.CellValue!.Text)])));

        static bool IsData(TableDefinitionPart part) => part.Table!.Name == "Data";
    }
}
