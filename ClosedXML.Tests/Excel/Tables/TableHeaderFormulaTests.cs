using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Formatting;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the fields of a table while a header cell has a formula. A new result can change the names of all fields, but a
/// field stays at its column with its properties.
/// </summary>
[TestFixture]
internal class TableHeaderFormulaTests
{
    [Test]
    [Issue("256")]
    public void Delete_of_the_column_with_the_formula_removes_its_field([Values("A1", "1+4", "\"n\"")] string formula, [Values] bool readFields, [Values] bool deleteColumn)
    {
        using var wb = CreateWorkbook(out var table, formula);
        var fields = readFields ? GetFields(table) : null;

        if (deleteColumn)
            table.Column(2).Delete();
        else
            table.Field(1).Delete();

        Assert.AreEqual("A1:B4", table.RangeAddress.ToString());
        Assert.AreEqual("a,c", GetNames(table));
        if (fields is not null)
            CollectionAssert.AreEqual(new[] { fields[0], fields[2] }, GetFields(table));

        AssertSavedNames(wb, "a,c");
    }

    [Test]
    [Issue("256")]
    public void Delete_of_a_field_that_gives_a_different_field_its_name_keeps_the_properties([Values] bool deleteColumn)
    {
        using var wb = CreateWorkbook(out var table, "\"a\"");
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        var fields = GetFields(table);
        fields[1].TotalsRowFunction = XLTotalsRowFunction.Sum;
        fields[2].TotalsRowLabel = "label";
        AssertSavedNames(wb, "a,a2,c");
        var ids = fields.Select(field => field.Id).ToList();
        var format = wb.Styles.RegisterDxFormat(fields[1].HeaderFormatValue ?? XLDxfValue.Empty);
        fields[1].DataFormatValue = format;
        ws.Range("B2:B4").FormulaA1 = "ROW()";
        fields[1].CalculatedColumnFormula = XLCalculatedColumnFormula.Create(fields[1], "ROW()", isArray: false);

        if (deleteColumn)
            table.Column(1).Delete();
        else
            table.Field("a").Delete();

        Assert.AreEqual("A1:B5", table.RangeAddress.ToString());
        Assert.AreEqual("a,c", GetNames(table));
        CollectionAssert.AreEqual(fields.Skip(1), GetFields(table));
        CollectionAssert.AreEqual(ids.Skip(1), GetFields(table).Select(field => field.Id));
        Assert.AreEqual(XLTotalsRowFunction.Sum, fields[1].TotalsRowFunction);
        Assert.AreEqual("SUBTOTAL(109,[a])", ws.Cell("A5").FormulaA1);
        Assert.AreEqual(9, ws.Cell("A5").Value);
        Assert.AreEqual("label", fields[2].TotalsRowLabel);
        Assert.AreSame(format, fields[1].DataFormatValue);
        Assert.AreEqual("ROW()", fields[1].GetCalculatedColumnFormula()?.Text);
        AssertSavedNames(wb, "a,c");
    }

    [Test]
    [Issue("256")]
    public void Held_field_has_the_new_name_after_a_calculation()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        var field = table.Field(1);
        Assert.AreEqual("first", field.Name);

        ws.Cell("H1").Value = "second";
        wb.RecalculateAllFormulas();

        Assert.AreEqual("second", field.Name);
        Assert.AreSame(field, table.Field("second"));
    }

    [Test]
    [Issue("256")]
    public void Held_field_can_get_its_old_name_after_a_calculation()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        var field = table.Field(1);
        ws.Cell("H1").Value = "second";
        wb.RecalculateAllFormulas();

        field.Name = "first";

        Assert.AreEqual("first", field.Name);
        Assert.AreEqual("first", ws.Cell("B1").Value);
        Assert.IsFalse(ws.Cell("B1").HasFormula);
        AssertSavedNames(wb, "a,first,c");
    }

    [Test]
    [Issue("256")]
    public void Held_field_has_the_last_result_after_the_removal_of_the_formula()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        var field = table.Field(1);
        ws.Cell("H1").Value = "second";
        wb.RecalculateAllFormulas();

        ws.Cell("B1").FormulaA1 = null;

        Assert.AreEqual("second", field.Name);
    }

    [Test]
    [Issue("256")]
    public void Members_of_a_held_field_use_its_column_after_a_calculation()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        var field = table.Field(1);
        ws.Cell("H1").Value = "second";
        wb.RecalculateAllFormulas();

        field.TotalsRowFunction = XLTotalsRowFunction.Sum;

        Assert.AreEqual("SUBTOTAL(109,[second])", field.TotalsRowFormulaA1);
        Assert.AreEqual(9, field.TotalsCell.Value);
        Assert.AreEqual("B1", field.HeaderCell.Address.ToString());
        Assert.AreEqual("B5", field.TotalsCell.Address.ToString());
        Assert.AreEqual("B1:B5", field.Column.RangeAddress.ToString());
        CollectionAssert.AreEqual(new[] { "B2", "B3", "B4" }, field.DataCells.Select(cell => cell.Address.ToString()));
        Assert.AreEqual(1, field.Index);

        ws.Cell("H1").Value = "third";
        wb.RecalculateAllFormulas();
        field.Delete();

        Assert.AreEqual("a,c", GetNames(table));
        Assert.AreEqual("A1:B5", table.RangeAddress.ToString());
        AssertSavedNames(wb, "a,c");
    }

    [Test]
    [Issue("256")]
    public void Name_of_a_held_field_does_not_throw_with_equal_header_texts()
    {
        using var wb = CreateWorkbook(out var table, "\"n\"");
        var field = table.Field(1);
        var ws = table.Worksheet;
        ws.Tables.Remove("Data");
        ws.Cell("C1").Value = "a";

        Assert.AreEqual("n", field.Name);
    }

    [TestCase("A1:D4", "a,a2,c,Column4", 0, 1, 2)]
    [TestCase("A1:B4", "a,a2", 0, 1)]
    [TestCase("B1:C4", "a,c", 1, 2)]
    [TestCase("B1:D4", "a,c,Column3", 1, 2)]
    [TestCase("A1:C6", "a,a2,c", 0, 1, 2)]
    [TestCase("A1:C3", "a,a2,c", 0, 1, 2)]
    [Issue("256")]
    public void Resize_keeps_the_fields_at_their_columns(string range, string names, params int[] keptFields)
    {
        foreach (var hasTotalsRow in new[] { false, true })
        {
            using var wb = CreateWorkbook(out var table, "\"a\"");
            var ws = table.Worksheet;
            if (hasTotalsRow)
            {
                table.ShowTotalsRow = true;
                table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
            }

            var fields = GetFields(table);

            table.Resize(range);

            Assert.AreEqual(range, table.RangeAddress.ToString());
            Assert.AreEqual(names, GetNames(table));
            CollectionAssert.AreEqual(keptFields.Select(index => fields[index]), GetFields(table).Take(keptFields.Length));
            Assert.IsTrue(ws.Cell("B1").HasFormula);
            if (hasTotalsRow)
                Assert.AreEqual(XLTotalsRowFunction.Sum, fields[1].TotalsRowFunction);

            AssertSavedNames(wb, names);
        }
    }

    [Test]
    [Issue("256")]
    public void Resize_to_the_left_keeps_the_fields_at_their_columns()
    {
        using var wb = CreateWorkbook(out var table, "\"a\"");
        table.Worksheet.Column(1).InsertColumnsBefore(1);
        var fields = GetFields(table);

        table.Resize("A1:D4");

        Assert.AreEqual("Column1,a,a2,c", GetNames(table));
        CollectionAssert.AreEqual(fields, GetFields(table).Skip(1));
        AssertSavedNames(wb, "Column1,a,a2,c");
    }

    [Test]
    [Issue("256")]
    public void Resize_to_a_different_header_row_gives_equal_formula_results_a_number()
    {
        using var wb = CreateWorkbook(out var table, "\"n\"");
        var ws = table.Worksheet;
        ws.Cell("B2").FormulaA1 = "A2";

        table.Resize("A2:C4");

        Assert.AreEqual("x,x2,y", GetNames(table));
        Assert.AreEqual("A2", ws.Cell("B2").FormulaA1);
        AssertSavedNames(wb, "x,x2,y");
    }

    [Test]
    [Issue("256")]
    public void New_rows_and_rows_of_the_table_keep_the_formula_and_the_fields()
    {
        using var wb = CreateWorkbook(out var table, "\"a\"");
        var ws = table.Worksheet;
        var fields = GetFields(table);

        table.AppendData(new[] { new object[] { "q", 5, "r" }, new object[] { "s", 6, "t" } });
        AssertFields("A1:C6");

        table.ReplaceData(new[] { new object[] { "q", 5, "r" } });
        AssertFields("A1:C2");

        table.ShowTotalsRow = true;
        fields[1].TotalsRowFunction = XLTotalsRowFunction.Sum;
        AssertFields("A1:C3");
        Assert.AreEqual("SUBTOTAL(109,[a2])", ws.Cell("B3").FormulaA1);
        Assert.AreEqual(5, ws.Cell("B3").Value);

        table.ShowTotalsRow = false;
        AssertFields("A1:C2");
        table.ShowTotalsRow = true;
        AssertFields("A1:C3");
        Assert.AreEqual("SUBTOTAL(109,[a2])", ws.Cell("B3").FormulaA1);
        Assert.AreEqual(5, ws.Cell("B3").Value);
        AssertSavedNames(wb, "a,a2,c");

        void AssertFields(string range)
        {
            Assert.AreEqual(range, table.RangeAddress.ToString());
            Assert.AreEqual("a,a2,c", GetNames(table));
            CollectionAssert.AreEqual(fields, GetFields(table));
            Assert.AreEqual("\"a\"", ws.Cell("B1").FormulaA1);
        }
    }

    // The table U has the header row C5:F5, and D5 has the formula. The new rows of the table Data write the cell C5.
    [TestCase("k", "\"m\"", false)]
    [TestCase("z", "\"m\"", true)]
    [TestCase("m", "\"m\"", true)]
    [TestCase("z2", "\"z\"", true)]
    [TestCase("k", "\"z\"", false)]
    [TestCase("k", "\"k\"", true)]
    [Issue("256")]
    public void New_rows_that_write_the_header_row_of_a_different_table_use_the_names_of_its_formulas(string value, string formula, bool throws)
    {
        using var wb = CreateWorkbook(out var table, "\"n\"");
        var ws = table.Worksheet;
        ws.Cell("C5").Value = "o";
        ws.Cell("D5").FormulaA1 = formula;
        ws.Cell("E5").Value = "z";
        ws.Range("C5:E6").CreateTable("U");
        _ = ws.Cell("D5").Value;
        var other = ws.Table("U");
        var cells = ws.CellsUsed().Cast<IXLCell>().Select(cell => $"{cell.Address}={cell.Value}").ToList();
        var record = new object[] { "v", 5, value };

        if (throws)
        {
            Assert.Throws<ArgumentException>(() => table.AppendData(new[] { record }));
            CollectionAssert.AreEqual(cells, ws.CellsUsed().Cast<IXLCell>().Select(cell => $"{cell.Address}={cell.Value}"));
            Assert.AreEqual("A1:C4", table.RangeAddress.ToString());
        }
        else
        {
            table.AppendData(new[] { record });
            Assert.AreEqual(value, other.Field(0).Name);
            Assert.AreEqual(formula, ws.Cell("D5").FormulaA1);
            Assert.DoesNotThrow(() => PackageEditor.Save(wb));
        }
    }

    [Test]
    [Issue("256")]
    public void Copy_of_an_extra_column_can_write_a_formula_to_the_header_row_of_a_different_table()
    {
        using var wb = CreateWorkbook(out var table, "\"n\"");
        var ws = table.Worksheet;
        ws.Cell("C4").FormulaA1 = "\"z\"";
        ws.Cell("D5").Value = "z";
        ws.Range("C5:D6").CreateTable("U");
        _ = ws.Table("U").Fields.Count();

        table.AppendData(new[] { new object[] { "v", 5 } }, propagateExtraColumns: true);
        wb.RecalculateAllFormulas();

        Assert.AreEqual("z2,z", GetNames((XLTable)ws.Table("U")));
        Assert.DoesNotThrow(() => PackageEditor.Save(wb));
    }

    [Test]
    [Issue("256")]
    public void Save_replaces_an_array_formula_with_cells_in_the_header_row_and_below_it([Values] bool evaluateFormulas)
    {
        using var original = CreateWorkbook(out _, "\"b\"");
        using var file = PackageEditor.Edit(PackageEditor.Save(original), "xl/worksheets/sheet1.xml", xml => xml.Replace(
            GetCell(xml, "B1"),
            "<x:c r=\"B1\" t=\"str\"><x:f t=\"array\" ref=\"B1:B2\">\"b\"</x:f><x:v>b</x:v></x:c>"));
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        Assert.IsTrue(ws.Cell("B2").HasArrayFormula);

        using var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions { ValidatePackage = true, EvaluateFormulasBeforeSaving = evaluateFormulas });

        Assert.IsFalse(ws.Range("B1:B2").Cells().Any(cell => cell.HasFormula));
        Assert.AreEqual("b", ws.Cell("B1").Value);
        AssertSavedNames(wb, "a,b,c");
        using var document = SpreadsheetDocument.Open(saved, false);
        var headerCell = document.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Cell>().Single(cell => cell.CellReference == "B1");
        Assert.IsNull(headerCell.CellFormula);
        Assert.AreEqual(CellValues.SharedString, headerCell.DataType!.Value);

        static string GetCell(string xml, string address)
        {
            var start = xml.IndexOf($"<x:c r=\"{address}\"", StringComparison.Ordinal);
            return xml.Substring(start, xml.IndexOf("</x:c>", start, StringComparison.Ordinal) + "</x:c>".Length - start);
        }
    }

    /// <summary>
    /// Creates the table <c>Data</c> in <c>A1:C4</c> with the header texts <c>a</c> and <c>c</c> and a formula in <c>B1</c>. The cell
    /// <c>H1</c> has the text <c>first</c>.
    /// </summary>
    private static XLWorkbook CreateWorkbook(out XLTable table, string formula)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[]
        {
            new object[] { "a", "b", "c" },
            new object[] { "x", 2, "y" },
            new object[] { "u", 3, "w" },
            new object[] { "p", 4, "q" }
        });
        ws.Cell("H1").Value = "first";
        table = (XLTable)ws.Range("A1:C4").CreateTable("Data");
        ws.Cell("B1").FormulaA1 = formula;
        wb.RecalculateAllFormulas();
        return wb;
    }

    private static List<XLTableField> GetFields(XLTable table) => table.Fields.ToList();

    private static string GetNames(XLTable table) => string.Join(",", table.Fields.Select(field => field.Name));

    private static void AssertSavedNames(XLWorkbook wb, string names)
    {
        using var file = PackageEditor.Save(wb);
        using var loaded = new XLWorkbook(file);
        var table = (XLTable)loaded.Table("Data");
        Assert.AreEqual(names, GetNames(table));
        Assert.AreEqual(names, string.Join(",", table.HeadersRow()!.Cells().Select(cell => cell.Value)));
        Assert.IsFalse(table.HeadersRow()!.Cells().Any(cell => cell.HasFormula));
        using var document = SpreadsheetDocument.Open(file, false);
        var columns = document.WorkbookPart!.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Single(part => part.Table!.Name == "Data").Table!.TableColumns!;
        Assert.AreEqual(names, string.Join(",", columns.Elements<TableColumn>().Select(column => column.Name!.Value)));
    }
}
