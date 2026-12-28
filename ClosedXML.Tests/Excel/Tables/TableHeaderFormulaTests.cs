using System;
using System.Collections.Generic;
using System.Data;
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

            // A range that ends above the totals row ends with the last data row.
            var newRange = ws.Range(range);
            var expectedRange = hasTotalsRow && newRange.RowCount() < table.RowCount()
                ? ws.Range(newRange.FirstCell(), newRange.LastCell().CellBelow()).RangeAddress.ToString()
                : range;

            table.Resize(range);

            Assert.AreEqual(expectedRange, table.RangeAddress.ToString());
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

    // The table U has the header row D5:F5, and E5 has the formula. The table Data is A1:C4. Its new row also writes the cell D5.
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
        ws.Cell("D5").Value = "o";
        ws.Cell("E5").FormulaA1 = formula;
        ws.Cell("F5").Value = "z";
        ws.Range("D5:F6").CreateTable("U");
        _ = ws.Cell("E5").Value;
        var other = ws.Table("U");
        var cells = ws.CellsUsed().Cast<IXLCell>().Select(cell => $"{cell.Address}={cell.Value}").ToList();
        var record = new object[] { "v", 5, "w", value };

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
            Assert.AreEqual(formula, ws.Cell("E5").FormulaA1);
            Assert.DoesNotThrow(() => PackageEditor.Save(wb));
        }
    }

    [Test]
    [Issue("256")]
    public void Copy_of_an_extra_column_cannot_write_a_formula_to_the_header_row_of_a_different_table()
    {
        using var wb = CreateWorkbook(out var table, "\"n\"");
        var ws = table.Worksheet;
        ws.Cell("C4").FormulaA1 = "\"z\"";
        ws.Cell("D5").Value = "z";
        ws.Range("C5:D6").CreateTable("U");
        _ = ws.Table("U").Fields.Count();

        // The table with the new row has the header cell C5.
        Assert.Throws<InvalidOperationException>(() => table.AppendData(new[] { new object[] { "v", 5 } }, propagateExtraColumns: true));
        wb.RecalculateAllFormulas();

        Assert.AreEqual("Column1,z", GetNames((XLTable)ws.Table("U")));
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

    [Test]
    [Issue("256")]
    public void Data_table_has_the_new_name_when_the_first_read_calculates_the_header_cell()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        SetFormulasWithoutResults(table);

        var dataTable = table.AsNativeDataTable();

        CollectionAssert.AreEqual(new[] { "a", "first", "c" }, dataTable.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        CollectionAssert.AreEqual(new[] { typeof(string), typeof(double), typeof(double) }, dataTable.Columns.Cast<DataColumn>().Select(column => column.DataType));
        CollectionAssert.AreEqual(new object[] { "x", 2.0, 2.0 }, dataTable.Rows[0].ItemArray);
        CollectionAssert.AreEqual(new object[] { "p", 4.0, 4.0 }, dataTable.Rows[2].ItemArray);
    }

    [Test]
    [Issue("256")]
    public void Dynamic_objects_have_equal_properties_when_the_first_read_calculates_the_header_cell()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        SetFormulasWithoutResults(table);

        var objects = table.AsDynamicEnumerable().Cast<IDictionary<string, object>>().ToList();

        Assert.AreEqual(3, objects.Count);
        foreach (var item in objects)
            CollectionAssert.AreEqual(new[] { "a", "first", "c" }, item.Keys);

        CollectionAssert.AreEqual(new XLCellValue[] { "p", 4, 4 }, objects[2].Values);
    }

    [Test]
    [Issue("256")]
    public void Data_table_reads_a_formula_that_gives_a_header_cell_a_result_through_a_spill_range()
    {
        using var wb = CreateWorkbook(out var table, "J1&\"!\"");
        var ws = table.Worksheet;
        ws.Cell("I1").SetDynamicFormulaA1("\"s\"&{1,2}");
        ws.Range("C2:C4").FormulaA1 = "J1";

        var dataTable = table.AsNativeDataTable();

        CollectionAssert.AreEqual(new[] { "a", "s2!", "c" }, dataTable.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        CollectionAssert.AreEqual(new object[] { "x", 2.0, "s2" }, dataTable.Rows[0].ItemArray);
    }

    [Test]
    [Issue("256")]
    public void Save_calculates_a_formula_that_gives_a_header_cell_a_result_through_a_spill_range([Values] bool evaluateFormulas)
    {
        using var wb = CreateWorkbook(out var table, "J1&\"!\"");
        table.Worksheet.Cell("I1").SetDynamicFormulaA1("\"s\"&{1,2}");

        using var saved = new MemoryStream();
        wb.SaveAs(saved, new SaveOptions { ValidatePackage = true, EvaluateFormulasBeforeSaving = evaluateFormulas });

        using var loaded = new XLWorkbook(saved);
        Assert.AreEqual("a,s2!,c", GetNames((XLTable)loaded.Table("Data")));
        Assert.AreEqual("s2!", loaded.Worksheet(1).Cell("B1").Value);
        Assert.AreEqual("a,s2!,c", GetNames(table));
    }

    [Test]
    public void Data_table_has_the_column_type_of_the_new_results()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("H2").Value = 5;
        ws.Range("C2:C4").FormulaA1 = "$H$2";
        wb.RecalculateAllFormulas();
        ws.Cell("H2").Value = "text";

        var dataTable = table.AsNativeDataTable();

        Assert.AreEqual(typeof(string), dataTable.Columns["c"]!.DataType);
        Assert.AreEqual("text", dataTable.Rows[0]["c"]);
    }

    [Test]
    [Issue("256")]
    public void Hide_of_the_header_row_keeps_the_new_name_of_a_formula_without_a_result()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        SetFormulasWithoutResults(table);

        table.ShowHeaderRow = false;

        Assert.AreEqual("a,first,c", GetNames(table));
        table.ShowHeaderRow = true;
        Assert.AreEqual("first", table.Worksheet.Cell("B1").Value);
        AssertSavedNames(wb, "a,first,c");
    }

    [Test]
    [Issue("256")]
    public void Hide_of_the_header_row_uses_the_name_that_an_empty_result_gives_a_different_formula()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = "B1&\"x\"";
        ws.Cell("B1").FormulaA1 = "IF(H1=\"first\",\"\",\"\")";

        table.ShowHeaderRow = false;

        Assert.AreEqual("Column2x,Column2,c", GetNames(table));
    }

    [Test]
    [Issue("256")]
    public void Copy_has_the_new_name_when_the_copy_calculates_the_header_cell([Values] bool copySheet, [Values] bool otherWorkbook)
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        SetFormulasWithoutResults(table);
        using var target = new XLWorkbook();
        var targetWorkbook = otherWorkbook ? target : wb;

        XLTable copy;
        if (copySheet)
            copy = (XLTable)table.Worksheet.CopyTo(targetWorkbook, "Copy").Tables.Single();
        else
            copy = (XLTable)table.CopyTo(targetWorkbook.AddWorksheet("Copy"));

        Assert.AreEqual("a,first,c", GetNames(table));
        Assert.AreEqual("a,first,c", GetNames(copy));
        Assert.AreEqual("first", copy.Worksheet.Cell("B1").Value);

        // Only the copy of the sheet has the text that the formula reads.
        Assert.AreEqual(copySheet, copy.Worksheet.Cell("B1").HasFormula);
        Assert.AreEqual("SUBTOTAL(109,[first])", copy.Worksheet.Cell("B5").FormulaA1);
        Assert.AreEqual(9, copy.Worksheet.Cell("B5").Value);
        PackageEditor.Save(targetWorkbook).Dispose();
    }

    [Test]
    [Issue("256")]
    public void Copy_keeps_the_names_when_the_formulas_give_the_names_of_other_fields()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        ws.Cell("H2").Value = "second";
        ws.Cell("A1").FormulaA1 = "H2";
        var target = wb.AddWorksheet();
        target.Cell("H1").Value = "second";
        target.Cell("H2").Value = "first";

        var copy = (XLTable)table.CopyTo(target);

        Assert.AreEqual("second,first,c", GetNames(copy));
        Assert.AreEqual("second", target.Cell("A1").Value);
        Assert.AreEqual("first", target.Cell("B1").Value);
    }

    [Test]
    [Issue("256")]
    public void Copy_of_a_sheet_with_two_changed_header_formulas_has_the_new_names()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = "\"\"";
        ws.Cell("B1").FormulaA1 = "\"a\"";

        var copy = (XLTable)ws.CopyTo("Copy").Tables.Single();

        Assert.AreEqual("Column1,a,c", GetNames(copy));
        Assert.AreEqual("Column1,a,c", GetNames(table));
    }

    [Test]
    [Issue("256")]
    public void Pivot_cache_has_the_names_of_the_fields()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = "\"c\"";
        ws.Cell("B1").FormulaA1 = "\"\"";

        var pivotTable = table.CreatePivotTable(wb.AddWorksheet().Cell("A3"), "Pivot");

        CollectionAssert.AreEqual(new[] { "c2", "Column2", "c" }, pivotTable.PivotCache.FieldNames);
        Assert.AreEqual("c2,Column2,c", GetNames(table));
        pivotTable.RowLabels.Add(table.Field(1).Name);
        AssertSavedNames(wb, "c2,Column2,c");
    }

    [Test]
    [Issue("256")]
    public void Row_finds_the_name_of_a_formula_without_a_result()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        SetFormulasWithoutResults(table);

        CollectionAssert.AreEqual(new XLCellValue[] { 2, 3, 4 }, table.DataRange!.Rows().Select(row => row.Field("first").Value));
        SetFormulasWithoutResults(table);
        Assert.AreEqual(4, table.DataRange!.Rows(row => row.Field("first").GetDouble() > 3).Single().RowNumber());
        SetFormulasWithoutResults(table);
        Assert.AreEqual("B2:B4", table.DataRange!.Column("first").RangeAddress.ToString());
        SetFormulasWithoutResults(table);
        Assert.AreEqual(1, table.Field("first").Index);
    }

    [Test]
    [Issue("256")]
    public void Row_does_not_find_the_old_name_of_a_formula_without_a_result()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        SetFormulasWithoutResults(table);
        var rowCount = 0;

        // The search throws at the first row. A read in a later row can't change the meaning of the name.
        Assert.Throws<ArgumentOutOfRangeException>(() => table.DataRange!.Rows(row =>
        {
            ++rowCount;
            return row.Field("b").GetDouble() + row.Field("c").GetDouble() > 0;
        }).Count());

        Assert.AreEqual(1, rowCount);
        Assert.Throws<ArgumentOutOfRangeException>(() => table.Field("b"));
    }

    [Test]
    [Issue("256")]
    public void Row_finds_the_column_that_has_the_name_now_when_a_different_column_had_it_before()
    {
        using var wb = CreateWorkbook(out var table, "H2");
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = "H1";
        ws.Cell("H1").Value = "Jan";
        ws.Cell("H2").Value = "Feb";
        wb.RecalculateAllFormulas();
        var dataRange = table.DataRange!;
        Assert.AreEqual("x", dataRange.FirstRow().Field("Jan").Value);
        Assert.AreEqual(2, dataRange.FirstRow().Field("Feb").Value);

        ws.Cell("H1").Value = "Feb";
        ws.Cell("H2").Value = "Mar";

        Assert.AreEqual("x", dataRange.FirstRow().Field("Feb").Value);
        Assert.AreEqual(2, dataRange.FirstRow().Field("Mar").Value);
        Assert.Throws<ArgumentOutOfRangeException>(() => dataRange.FirstRow().Field("Jan"));
    }

    [Test]
    [Issue("256")]
    public void Row_finds_the_column_that_gets_the_old_name_of_a_formula_as_a_constant_text()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var dataRange = table.DataRange!;
        Assert.AreEqual(2, dataRange.FirstRow().Field("first").Value);
        table.Worksheet.Cell("H1").Value = "second";
        wb.RecalculateAllFormulas();

        table.Field(0).Name = "first";

        Assert.AreEqual("x", dataRange.FirstRow().Field("first").Value);
        Assert.AreEqual(2, dataRange.FirstRow().Field("second").Value);
    }

    [Test]
    [Issue("256")]
    public void Row_finds_the_name_while_a_loop_writes_the_rows()
    {
        using var wb = CreateWorkbook(out var table, "\"n\"&C4");
        var dataRange = table.DataRange!;

        foreach (var row in dataRange.Rows())
            row.Field("nq").Value = row.RowNumber() * 10;

        CollectionAssert.AreEqual(new XLCellValue[] { 20, 30, 40 }, dataRange.Column(2).Cells().Select(cell => cell.Value));
        dataRange.LastRow().Field("c").Value = "z";
        Assert.AreEqual(40, dataRange.LastRow().Field("nz").Value);
        Assert.Throws<ArgumentOutOfRangeException>(() => dataRange.LastRow().Field("nq"));
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_uses_a_change_of_a_different_sheet()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").Value = "old";
        table.Worksheet.Cell("B1").FormulaA1 = "Other!A1";
        Assert.AreEqual(1, table.Field("old").Index);

        other.Cell("A1").Value = "new";

        Assert.AreEqual(1, table.Field("new").Index);
        Assert.Throws<ArgumentOutOfRangeException>(() => table.Field("old"));
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_uses_the_last_result_of_a_formula_that_fails()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        table.Worksheet.Cell("B1").FormulaA1 = "B1&\"x\"";

        Assert.AreEqual(1, table.Field("b").Index);
        Assert.AreEqual(1, table.Field("b").Index);
        Assert.IsTrue(table.Worksheet.Cell("B1").NeedsRecalculation);
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_during_a_calculation_does_not_start_a_calculation()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("K1").FormulaA1 = "1&\"x\"";
        ws.Cell("K2").FormulaA1 = "2&\"x\"";
        ws.Cell("B1").FormulaA1 = "H1";
        var indexes = new List<int>();
        var needsCalculation = new List<bool>();
        var records = new CallbackCollection<XLCalculationRecord>(() =>
        {
            // The first record comes before the calculation of the header cell.
            if (indexes.Count > 0)
                return;

            indexes.Add(table.Field("b").Index);
            needsCalculation.Add(ws.Cell("B1").NeedsRecalculation);
        });

        wb.RecalculateAllFormulas([], records);

        CollectionAssert.AreEqual(new[] { 1 }, indexes);
        CollectionAssert.AreEqual(new[] { true }, needsCalculation);
        Assert.AreEqual(2, records.Count);
        Assert.AreEqual(1, table.Field("first").Index);
    }

    [Test]
    [Issue("256")]
    public void Row_does_not_find_the_old_name_after_a_new_constant_text()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var row = table.DataRange!.FirstRow();
        Assert.AreEqual(2, row.Field("b").Value);

        table.Field(1).Name = "new";

        Assert.AreEqual(2, row.Field("new").Value);
        Assert.Throws<ArgumentOutOfRangeException>(() => row.Field("b"));
    }

    [Test]
    [Issue("256")]
    public void Sort_finds_the_name_of_a_formula_without_a_result()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        SetFormulasWithoutResults(table);

        table.Sort("first DESC");

        Assert.AreEqual("a,first,c", GetNames(table));
        CollectionAssert.AreEqual(new XLCellValue[] { 4, 3, 2 }, table.Worksheet.Range("B2:B4").Cells().Select(cell => cell.Value));
    }

    [Test]
    [Issue("256")]
    public void Sort_finds_a_name_with_a_comma_of_a_formula_without_a_result()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        table.Worksheet.Cell("H1").Value = "x, y";
        table.Worksheet.Cell("B1").FormulaA1 = "H1";

        table.Sort("x, y DESC, a");

        CollectionAssert.AreEqual(new XLCellValue[] { 4, 3, 2 }, table.Worksheet.Range("B2:B4").Cells().Select(cell => cell.Value));
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_uses_the_result_after_an_empty_header_cell_gets_its_name()
    {
        using var wb = CreateWorkbook(out var table, "A1&\"!\"");
        var ws = table.Worksheet;
        ws.Cell("A1").Clear(XLClearOptions.Contents);

        Assert.AreEqual(1, table.Field("Column1!").Index);

        Assert.Throws<ArgumentOutOfRangeException>(() => table.Field("!"));
        Assert.IsFalse(ws.Cell("B1").NeedsRecalculation);
        Assert.AreEqual("Column1!", ws.Cell("B1").Value);
        Assert.AreEqual(1, table.Field("Column1!").Index);
        Assert.AreEqual("Column1,Column1!,c", GetNames(table));
        AssertSavedNames(wb, "Column1,Column1!,c");
    }

    [Test]
    [Issue("256")]
    public void Data_table_has_the_name_that_an_empty_header_cell_gives_a_formula()
    {
        using var wb = CreateWorkbook(out var table, "A1&\"!\"");
        table.Worksheet.Range("C2:C4").FormulaA1 = "$A$1";
        wb.RecalculateAllFormulas();
        table.Worksheet.Cell("A1").Clear(XLClearOptions.Contents);

        var dataTable = table.AsNativeDataTable();

        CollectionAssert.AreEqual(new[] { "Column1", "Column1!", "c" }, dataTable.Columns.Cast<DataColumn>().Select(column => column.ColumnName));
        CollectionAssert.AreEqual(new object[] { "x", 2.0, "Column1" }, dataTable.Rows[0].ItemArray);
    }

    [Test]
    [Issue("256")]
    public void Pivot_cache_and_copy_have_the_name_that_an_empty_header_cell_gives_a_formula()
    {
        using var wb = CreateWorkbook(out var table, "A1&\"!\"");
        table.Worksheet.Cell("A1").Clear(XLClearOptions.Contents);
        var pivotTable = table.CreatePivotTable(wb.AddWorksheet().Cell("A3"), "Pivot");
        CollectionAssert.AreEqual(new[] { "Column1", "Column1!", "c" }, pivotTable.PivotCache.FieldNames);

        table.Field(0).Name = "a";
        table.Worksheet.Cell("A1").Clear(XLClearOptions.Contents);
        var copy = (XLTable)table.Worksheet.CopyTo("Copy").Tables.Single();
        Assert.AreEqual("Column1,Column1!,c", GetNames(copy));
        Assert.AreEqual("Column1,Column1!,c", GetNames(table));
    }

    [Test]
    [Issue("256")]
    public void Save_has_the_names_that_empty_header_cells_give_the_formulas_of_two_tables()
    {
        using var wb = CreateWorkbook(out var table, "D1&A1&\"!\"");
        var ws = table.Worksheet;
        ws.Cell("K1").InsertData(new object[] { new object[] { "k", "l" }, new object[] { 1, 2 } });
        var other = (XLTable)ws.Range("K1:L2").CreateTable("Other");
        ws.Cell("L1").FormulaA1 = "B1&K1&\"?\"";
        ws.Cell("D1").FormulaA1 = "K1";
        wb.RecalculateAllFormulas();
        ws.Cell("A1").Clear(XLClearOptions.Contents);
        ws.Cell("K1").Clear(XLClearOptions.Contents);

        AssertSavedNames(wb, "Column1,Column1Column1!,c");

        Assert.AreEqual("Column1,Column1Column1!Column1?", GetNames(other));
        Assert.IsFalse(ws.Cell("L1").NeedsRecalculation);
        AssertSavedNames(wb, "Column1,Column1Column1!,c");
    }

    [Test]
    [Issue("256")]
    public void Name_of_an_empty_header_cell_does_not_depend_on_an_old_result([Values] bool calculate)
    {
        using var wb = CreateWorkbook(out var table, "\"Column1\"");
        var ws = table.Worksheet;
        ws.Cell("B1").FormulaA1 = "H1";
        ws.Cell("A1").Clear(XLClearOptions.Contents);
        if (calculate)
            wb.RecalculateAllFormulas();

        Assert.AreEqual(1, table.Field("first").Index);

        // The formulas of the workbook can use Column1 for the second column at the time of the clear.
        Assert.AreEqual("Column2,first,c", GetNames(table));
        ws.Cell("H1").Value = "Column2";
        Assert.AreEqual(1, table.Field("Column22").Index);
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_calculates_again_when_a_new_name_changes_the_formula_of_a_total()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("B1").FormulaA1 = "\"n\"&B5";

        Assert.AreEqual(1, table.Field("n9").Index);

        Assert.AreEqual("SUBTOTAL(109,[n9])", ws.Cell("B5").FormulaA1);
        Assert.IsFalse(ws.Cell("B1").NeedsRecalculation);
        Assert.IsFalse(ws.Cell("B5").NeedsRecalculation);
    }

    [TestCase("count")]
    [TestCase("position")]
    [TestCase("header row")]
    [TestCase("save")]
    [TestCase("search in a different table")]
    [Issue("256")]
    public void Search_by_name_after_a_different_read_finds_an_earlier_result(string read)
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        ws.Cell("J1").InsertData(new object[] { "x", 1 });
        ws.Cell("J1").FormulaA1 = "\"n\"&H1";
        var otherTable = ws.Range("J1:J2").CreateTable("Other");
        Assert.AreEqual(1, table.Field("first").Index);

        ws.Cell("H1").Value = "second";
        wb.RecalculateAllFormulas();
        switch (read)
        {
            case "count":
                Assert.AreEqual(3, table.Fields.Count());
                break;
            case "position":
                Assert.AreEqual("second", table.Field(1).Name);
                break;
            case "header row":
                Assert.AreEqual("second", table.HeadersRow()!.Cell(2).GetText());
                break;
            case "save":
                using (var file = new MemoryStream())
                    wb.SaveAs(file);
                break;
            default:
                Assert.AreEqual(0, otherTable.Field("nsecond").Index);
                break;
        }

        ws.Cell("H1").Value = "first";
        wb.RecalculateAllFormulas();

        Assert.AreEqual(1, table.Field("first").Index);
        Assert.AreEqual("first", table.Field(1).Name);
        Assert.Throws<ArgumentOutOfRangeException>(() => table.Field("second"));
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_finds_the_column_after_two_names_change_places_two_times()
    {
        using var wb = CreateWorkbook(out var table, "H1");
        var ws = table.Worksheet;
        ws.Cell("A1").FormulaA1 = "H2";
        SetHeaders("Jan", "Feb");
        Assert.AreEqual(0, table.Field("Jan").Index);

        SetHeaders("Feb", "Jan");
        Assert.AreEqual(3, table.Fields.Count());
        SetHeaders("Jan", "Feb");

        Assert.AreEqual("x", table.DataRange!.Row(1).Field("Jan").Value.GetText());
        Assert.AreEqual(1, table.Field("Feb").Index);

        void SetHeaders(string first, string second)
        {
            ws.Cell("H2").Value = first;
            ws.Cell("H1").Value = second;
            wb.RecalculateAllFormulas();
        }
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_ends_for_header_formulas_with_a_circular_reference()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("B1").FormulaA1 = "C1&\"x\"";
        ws.Cell("C1").FormulaA1 = "B1&\"y\"";
        ws.Cell("A1").Clear(XLClearOptions.Contents);

        // The calculation stops at the cell that closes the circle. This cell keeps its old result.
        Assert.AreEqual(2, table.Field("by").Index);
        Assert.AreEqual("Column1,b,by", GetNames(table));
        Assert.IsTrue(ws.Cell("B1").NeedsRecalculation);
        var version = wb.CalcEngine.ContentVersion;
        Assert.AreEqual(1, table.Field("b").Index);
        Assert.AreEqual(version, wb.CalcEngine.ContentVersion);
        AssertSavedNames(wb, "Column1,b,by");
        AssertSavedNames(wb, "Column1,b,by");
    }

    [Test]
    [Issue("256")]
    public void Search_by_name_ends_for_a_header_formula_that_changes_after_each_calculation()
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("B1").FormulaA1 = "RAND()&B5";

        Assert.Throws<ArgumentOutOfRangeException>(() => table.Field("b"));

        var name = ws.Cell("B1").CachedValue.ToString();
        var version = wb.CalcEngine.ContentVersion;
        Assert.AreEqual(1, table.Field(name).Index);
        Assert.AreEqual(version, wb.CalcEngine.ContentVersion);
        Assert.AreEqual(name, table.Field(1).Name);
    }

    [Test]
    [Issue("256")]
    public void Save_writes_one_name_when_an_earlier_sheet_calculates_the_header_cell(
        [Values("RAND()", "RAND()&B5", "NOW()&RAND()")] string formula, [Values] bool evaluate, [Values] bool hyperlink)
    {
        using var wb = CreateWorkbookWithTotal(out var table, formula);
        var first = wb.AddWorksheet("First", 1);
        first.Cell("A1").FormulaA1 = "Sheet1!B1";
        if (hyperlink)
            first.Cell("A1").SetHyperlink(new XLHyperlink("Sheet1!A1"));

        for (var i = 0; i < 2; ++i)
        {
            using var file = new MemoryStream();
            wb.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = evaluate, ValidatePackage = true });

            AssertFileHasOneName(file, "Data");
            Assert.AreEqual(formula, table.Worksheet.Cell("B1").FormulaA1);
        }
    }

    [Test]
    [Issue("256")]
    public void Copy_has_one_name_for_a_header_formula_that_changes_after_each_calculation(
        [Values("RAND()", "RAND()&SUM(C2:C4)")] string formula, [Values] bool isSheet, [Values] bool isOtherWorkbook)
    {
        using var wb = CreateWorkbookWithTotal(out var table, formula);
        using var otherWorkbook = new XLWorkbook();
        var target = isOtherWorkbook ? otherWorkbook : wb;

        var sheet = isSheet
            ? isOtherWorkbook ? table.Worksheet.CopyTo(target, "Copy") : table.Worksheet.CopyTo("Copy")
            : table.CopyTo(target.AddWorksheet("Copy")).Worksheet;

        var copy = (XLTable)sheet.Tables.Single();
        var name = copy.Field(1).Name;
        Assert.AreEqual($"SUBTOTAL(109,[{name}])", sheet.Cell("B5").FormulaA1);
        Assert.AreEqual(XLTotalsRowFunction.Sum, copy.Field(1).TotalsRowFunction);
        Assert.AreEqual(9, sheet.Cell("B5").Value);
        Assert.AreEqual($"SUBTOTAL(109,[{table.Field(1).Name}])", table.Worksheet.Cell("B5").FormulaA1);
        using var file = PackageEditor.Save(target);
        AssertFileHasOneName(file, copy.Name);
    }

    [Test]
    [Issue("256")]
    public void Copy_of_a_range_does_not_change_the_names_of_the_table([Values] bool isOtherSheet)
    {
        using var wb = CreateWorkbookWithTotal(out var table, "RAND()");
        var ws = table.Worksheet;

        table.AsRange().CopyTo(isOtherSheet ? wb.AddWorksheet("Copy").Cell("A1") : ws.Cell("K1"));

        Assert.AreEqual($"SUBTOTAL(109,[{table.Field(1).Name}])", ws.Cell("B5").FormulaA1);
        Assert.AreEqual(9, ws.Cell("B5").Value);
        using var file = PackageEditor.Save(wb);
        AssertFileHasOneName(file, "Data");
    }

    [Test]
    [Issue("256")]
    public void Data_table_and_hidden_header_row_have_one_name_for_a_header_formula_that_changes_after_each_calculation()
    {
        using var wb = CreateWorkbookWithTotal(out var table, "RAND()");
        var ws = table.Worksheet;

        var dataTable = table.AsNativeDataTable();

        Assert.AreEqual(table.Field(1).Name, dataTable.Columns[1].ColumnName);
        ws.Cell("B1").FormulaA1 = "RAND()&B5";
        table.ShowHeaderRow = false;
        Assert.AreEqual($"SUBTOTAL(109,[{table.Field(1).Name}])", ws.Cell("B5").FormulaA1);
        Assert.AreEqual(9, ws.Cell("B5").Value);
    }

    [Test]
    [Issue("256")]
    public void Hidden_header_row_has_the_same_names_as_a_search([Values] bool search)
    {
        using var wb = CreateWorkbook(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("B1").FormulaA1 = "\"Column1\"";
        ws.Cell("C1").FormulaA1 = "A1&\"!\"";
        ws.Cell("A1").Clear(XLClearOptions.Contents);
        if (search)
            Assert.AreEqual(1, table.Field("Column12").Index);

        table.ShowHeaderRow = false;

        Assert.AreEqual("Column1,Column12,Column1!", GetNames(table));
    }

    [Test]
    [Issue("312")]
    public void Copy_keeps_a_header_formula_that_reads_the_total_of_its_column([Values] bool copySheet, [Values] bool otherWorkbook, [Values] bool isCalculated)
    {
        using var wb = CreateWorkbookWithTotal(out var table, "\"n\"&B5");
        table.Field(0).TotalsRowLabel = "Total";
        if (isCalculated)
            Assert.AreEqual("n9", table.Worksheet.Cell("B1").Value);

        using var target = new XLWorkbook();
        var targetWorkbook = otherWorkbook ? target : wb;
        var copy = (XLTable)(copySheet
            ? table.Worksheet.CopyTo(targetWorkbook, "Copy").Tables.Single()
            : table.CopyTo(targetWorkbook.AddWorksheet("Copy")));

        foreach (var checkedTable in new[] { copy, table })
        {
            var ws = checkedTable.Worksheet;
            Assert.AreEqual("a,n9,c", GetNames(checkedTable));
            Assert.AreEqual("\"n\"&B5", ws.Cell("B1").FormulaA1);
            Assert.AreEqual("n9", ws.Cell("B1").Value);
            Assert.AreEqual("SUBTOTAL(109,[n9])", ws.Cell("B5").FormulaA1);
            Assert.AreEqual(9, ws.Cell("B5").Value);
            Assert.AreEqual("Total", checkedTable.Field(0).TotalsRowLabel);
        }

        // The copy has its own total.
        copy.Worksheet.Cell("B2").Value = 12;
        Assert.AreEqual("n19", copy.Worksheet.Cell("B1").Value);
        Assert.AreEqual("n9", table.Worksheet.Cell("B1").Value);
        using var file = PackageEditor.Save(targetWorkbook);
        AssertFileHasOneName(file, copy.Name);
    }

    [Test]
    [Issue("312")]
    public void Copy_of_a_sheet_keeps_header_formulas_that_read_the_totals_of_other_tables_and_defined_names([Values] bool otherWorkbook)
    {
        using var wb = CreateWorkbookWithTotal(out var table, "\"b\"");
        var ws = table.Worksheet;
        ws.Cell("E1").InsertData(new object[] { new object[] { "e", "f" }, new object[] { 1, 10 }, new object[] { 2, 20 }, new object[] { 3, 30 } });
        var second = ws.Range("E1:F4").CreateTable("Second");
        second.ShowTotalsRow = true;
        second.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("B1").FormulaA1 = "\"n\"&F5";
        ws.Cell("E1").FormulaA1 = "\"m\"&B5";
        ws.DefinedNames.Add("Suffix", "={\"x\"}");
        ws.Cell("F1").FormulaA1 = "\"f\"&Suffix";
        using var target = new XLWorkbook();

        var copy = otherWorkbook ? ws.CopyTo(target, "Copy") : ws.CopyTo("Copy");

        Assert.AreEqual("\"n\"&F5", copy.Cell("B1").FormulaA1);
        Assert.AreEqual("n60", copy.Cell("B1").Value);
        Assert.AreEqual("\"m\"&B5", copy.Cell("E1").FormulaA1);
        Assert.AreEqual("m9", copy.Cell("E1").Value);
        Assert.AreEqual("\"f\"&Suffix", copy.Cell("F1").FormulaA1);
        Assert.AreEqual("fx", copy.Cell("F1").Value);
        CollectionAssert.AreEqual(new[] { "a,n60,c", "m9,fx" }, copy.Tables.OrderBy(t => t.RangeAddress.FirstAddress.ColumnNumber).Select(t => GetNames((XLTable)t)));
    }

    [Test]
    [Issue("312")]
    public void Copy_of_a_sheet_with_equal_header_texts_throws_before_a_change()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").Value = "x";
        ws.Range("A1:B2").CreateTable();

        Assert.Throws<ArgumentException>(() => ws.CopyTo("Copy"));

        Assert.AreEqual(1, wb.Worksheets.Count);
    }

    [TestCase("\"n\"&B1", "b")]
    [TestCase("\"n\"&B4", "b")]
    [TestCase("\"n\"&SUM(B2:B3)", "n5")]
    [Issue("312")]
    public void New_table_with_a_header_formula_that_reads_its_own_column_does_not_throw(string formula, string name)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { new object[] { "a", "b" }, new object[] { 1, 2 }, new object[] { 1, 3 } });
        ws.Cell("B4").FormulaA1 = "SUBTOTAL(109,Data[b])";
        ws.Cell("B1").FormulaA1 = formula;

        // The table has no totals row, so B4 is a data cell of the column. Thus "n"&B4 is a circular reference.
        var table = (XLTable)ws.Range("A1:B4").CreateTable("Data");

        Assert.AreEqual("a," + name, GetNames(table));
        Assert.AreEqual(formula, ws.Cell("B1").FormulaA1);
        PackageEditor.Save(wb).Dispose();
    }

    [Test]
    [Issue("312")]
    public void Load_does_not_calculate_a_header_formula_without_a_result([Values("\"n\"&B5", "Other!A1")] string formula, [Values("", " t=\"str\"")] string type)
    {
        using var wb = CreateWorkbookWithTotal(out var table, "\"b\"");
        wb.AddWorksheet("Other").Cell("A1").Value = "n9";
        table.Worksheet.Cell("H2").FormulaA1 = "Other!A1";
        table.Worksheet.Cell("H3").FormulaA1 = "B1&1";
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: true, evaluateFormulae: true);
        using var file = PackageEditor.Edit(saved, "xl/worksheets/sheet1.xml", sheet =>
        {
            sheet = System.Text.RegularExpressions.Regex.Replace(sheet, "<x:c r=\"B1\"[^>]*>.*?</x:c>", "<x:c r=\"B1\"" + type + "><x:f>" + System.Security.SecurityElement.Escape(formula) + "</x:f></x:c>");
            return System.Text.RegularExpressions.Regex.Replace(sheet, "(<x:c r=\"(?:B5|H2)\")[^>]*>(<x:f>.*?</x:f>)<x:v>.*?</x:v></x:c>", "$1>$2</x:c>");
        });

        using var loaded = new XLWorkbook(file);

        // The field has the name of the table part until the calculation.
        var loadedTable = (XLTable)loaded.Table("Data");
        var ws = loadedTable.Worksheet;
        Assert.AreEqual(formula, ws.Cell("B1").FormulaA1);
        Assert.IsTrue(((XLCell)ws.Cell("B1")).NeedsRecalculation);
        Assert.AreEqual("a,b,c", GetNames(loadedTable));

        // The file has the result b1 for this formula.
        Assert.AreEqual("b1", ((XLCell)ws.Cell("H3")).CachedValue);
        Assert.AreEqual("n91", ws.Cell("H3").Value);
        Assert.AreEqual("n9", ws.Cell("H2").Value);
        Assert.AreEqual("n9", ws.Cell("B1").Value);
        Assert.AreEqual("a,n9,c", GetNames(loadedTable));
        Assert.AreEqual(9, ws.Cell("B5").Value);
    }

    /// <summary>
    /// The header cell <c>B1</c> has the text <c>b</c> until a calculation gives it the text of <c>H1</c>.
    /// </summary>
    private static void SetFormulasWithoutResults(XLTable table)
    {
        var ws = table.Worksheet;
        ws.Cell("B1").Value = "b";
        ws.Cell("B1").FormulaA1 = "H1";
        ws.Range("C2:C4").FormulaA1 = "ROW()";
        Assert.AreEqual("a,b,c", GetNames(table));
    }

    private sealed class CallbackCollection<T>(Action onAdd) : System.Collections.ObjectModel.Collection<T>
    {
        protected override void InsertItem(int index, T item)
        {
            onAdd();
            base.InsertItem(index, item);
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

    /// <summary>
    /// Create a workbook with a sum in <c>B5</c>. The table has a formula in <c>B1</c>.
    /// </summary>
    private static XLWorkbook CreateWorkbookWithTotal(out XLTable table, string formula)
    {
        var wb = CreateWorkbook(out table, "\"b\"");
        table.ShowTotalsRow = true;
        table.Field(1).TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.Worksheet.Cell("B1").FormulaA1 = formula;
        return wb;
    }

    [Test]
    [Issue("230")]
    public void Copy_and_new_table_keep_a_quote_at_the_start_of_the_result()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("F1").Value = "''name";
        ws.Cell("A1").InsertData(new object[] { ("a", "b"), (1, 2) });
        ws.Cell("A1").SetDynamicFormulaA1("F1");
        ws.Cell("B1").FormulaA1 = "F1&\"2\"";
        var table = ws.Range("A1:B2").CreateTable("Data");

        // The new table replaces the dynamic formula. The formula of the copy has an empty cell in its sheet.
        Assert.AreEqual("'name,'name2", GetNames((XLTable)table));
        var copy = table.CopyTo(wb.AddWorksheet());
        Assert.AreEqual("'name,'name2", GetNames((XLTable)copy));
        Assert.AreEqual("'name,'name2", string.Join(",", copy.HeadersRow()!.Cells().Select(cell => cell.Value)));
    }

    /// <summary>
    /// The table part, the header cell and the total of the second column must have the same name.
    /// </summary>
    private static void AssertFileHasOneName(Stream file, string tableName)
    {
        using var loaded = new XLWorkbook(file);
        var table = loaded.Table(tableName);
        var name = table.HeadersRow()!.Cell(2).Value.GetText();
        Assert.AreEqual($"SUBTOTAL(109,[{name}])", table.TotalsRow()!.Cell(2).FormulaA1);
        using var document = SpreadsheetDocument.Open(file, false);
        var columns = document.WorkbookPart!.WorksheetParts
            .SelectMany(part => part.TableDefinitionParts)
            .Single(part => part.Table!.Name == tableName).Table!.TableColumns!;
        Assert.AreEqual(name, columns.Elements<TableColumn>().ElementAt(1).Name!.Value);
    }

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
