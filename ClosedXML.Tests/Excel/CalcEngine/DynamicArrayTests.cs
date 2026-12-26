using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Excel.CalcEngine.Visitors;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The calculation of dynamic array formulas, their spill ranges and the spill range operator.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
[Issue("158")]
public class DynamicArrayTests
{
    private const string MainNs = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}";

    #region Spill

    [Test]
    public void Array_result_spills_from_formula_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C2").SetDynamicFormulaA1("=A1:A3*{1,10}");

        AssertValues(ws, "C2:D4", 1, 10, 2, 20, 3, 30);
        Assert.IsTrue(ws.Cell("C2").HasDynamicFormula);
        Assert.IsTrue(ws.Cell("C2").HasFormula);
        Assert.IsFalse(ws.Cell("C2").HasArrayFormula);
        Assert.IsFalse(ws.Cell("C3").HasDynamicFormula);
        Assert.IsFalse(ws.Cell("C3").HasFormula);
        Assert.AreEqual("C2:D4", ws.Cell("C2").FormulaReference?.ToString());
        Assert.IsNull(ws.Cell("C3").FormulaReference);
    }

    [Test]
    public void Read_of_spill_cell_calculates_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");

        Assert.AreEqual(3, ws.Cell("C3").Value);
        Assert.IsFalse(ws.Cell("C3").NeedsRecalculation);

        ws.Cell("A3").Value = 30;
        Assert.IsTrue(ws.Cell("C3").NeedsRecalculation);
        Assert.AreEqual(30, ws.Cell("C3").Value);
    }

    [Test]
    public void Legacy_formula_keeps_implicit_intersection()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C2").FormulaA1 = "A1:A3*2";
        ws.Cell("D2").SetDynamicFormulaA1("@A1:A3*2");

        Assert.AreEqual(4, ws.Cell("C2").Value);
        Assert.AreEqual(4, ws.Cell("D2").Value);
        Assert.AreEqual("D2:D2", ws.Cell("D2").FormulaReference?.ToString());
        AssertBlank(ws, "C1", "C3", "D1", "D3");
    }

    [Test]
    public void Single_value_result_uses_only_formula_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("SUM(A1:A3*A1:A3)");
        ws.Cell("C2").Value = "other";

        Assert.AreEqual(14, ws.Cell("C1").Value);
        Assert.AreEqual("other", ws.Cell("C2").Value);
    }

    [Test]
    public void Blank_cell_and_text_and_error_spill_as_values()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "text";
        ws.Cell("A3").Value = XLError.NoValueAvailable;
        ws.Cell("A4").Value = true;
        ws.Cell("C1").SetDynamicFormulaA1("A1:A4");

        Assert.AreEqual("text", ws.Cell("C1").Value);
        Assert.AreEqual(0, ws.Cell("C2").Value);
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("C3").Value);
        Assert.AreEqual(true, ws.Cell("C4").Value);
    }

    [Test]
    public void Smaller_result_removes_old_values()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("B1").Value = 1;
        ws.Cell("C1").SetDynamicFormulaA1("IF(B1=1,A1:A3,A1)");
        ws.Cell("E1").FormulaA1 = "COUNT(C1:C10)";
        AssertValues(ws, "C1:C3", 1, 2, 3);
        Assert.AreEqual(3, ws.Cell("E1").Value);

        ws.Cell("B1").Value = 2;
        Assert.AreEqual(1, ws.Cell("C1").Value);
        AssertBlank(ws, "C2", "C3");
        Assert.AreEqual(1, ws.Cell("E1").Value);
    }

    [Test]
    public void Removed_formula_removes_spill_values()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Cell("C1").SetDynamicFormulaA1(string.Empty);
        Assert.IsFalse(ws.Cell("C1").HasFormula);
        AssertBlank(ws, "C2", "C3");

        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);
        ws.Cell("C1").Value = 5;
        Assert.AreEqual(5, ws.Cell("C1").Value);
        AssertBlank(ws, "C2", "C3");
    }

    [Test]
    public void Legacy_formula_replaces_dynamic_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Cell("C1").FormulaA1 = "A1:A3";
        Assert.IsFalse(ws.Cell("C1").HasDynamicFormula);
        Assert.AreEqual(1, ws.Cell("C1").Value);
        AssertBlank(ws, "C2", "C3");
    }

    [Test]
    public void Reference_of_dynamic_formula_cannot_be_set()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.Throws<ArgumentException>(() => ws.Cell("C1").FormulaReference = ws.Range("C1:C2").RangeAddress);
        Assert.Throws<ArgumentException>(() => ws.Cell("C1").FormulaReference = null);
    }

    [Test]
    public void Dynamic_formula_is_not_set_in_inferior_cell_of_merged_range()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("B1:B2").Merge();
        ws.Cell("B2").SetDynamicFormulaA1("1+1");
        Assert.IsFalse(ws.Cell("B2").HasFormula);
    }

    #endregion

    #region Blocked spill

    [Test]
    public void Used_cell_blocks_spill_until_it_is_clear()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C3").Value = "block";
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");

        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        AssertBlank(ws, "C2");
        Assert.AreEqual("block", ws.Cell("C3").Value);
        Assert.AreEqual("C1:C1", ws.Cell("C1").FormulaReference?.ToString());

        ws.Cell("C3").Clear();
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Formula_blocks_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C2").FormulaA1 = "1+1";
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        Assert.AreEqual(2, ws.Cell("C2").Value);

        ws.Cell("C2").FormulaA1 = string.Empty;
        ws.Cell("C2").Value = Blank.Value;
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Write_to_spill_cell_blocks_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("E1").FormulaA1 = "SUM(C2:C3)";
        Assert.AreEqual(5, ws.Cell("E1").Value);

        ws.Cell("C2").Value = 100;
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        Assert.AreEqual(100, ws.Cell("C2").Value);
        AssertBlank(ws, "C3");
        Assert.AreEqual(100, ws.Cell("E1").Value);

        // An empty value removes the block, and the formula spills again.
        ws.Cell("C2").Value = Blank.Value;
        AssertValues(ws, "C1:C3", 1, 2, 3);
        Assert.AreEqual(5, ws.Cell("E1").Value);
    }

    [TestCase("formula")]
    [TestCase("dynamic formula")]
    [TestCase("array formula")]
    [TestCase("rich text")]
    [TestCase("inserted data")]
    public void Each_content_of_spill_cell_blocks_spill(string content)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        switch (content)
        {
            case "formula":
                ws.Cell("C2").FormulaA1 = "5";
                break;
            case "dynamic formula":
                ws.Cell("C2").SetDynamicFormulaA1("5");
                break;
            case "array formula":
                ws.Range("C2:D2").FormulaArrayA1 = "5";
                break;
            case "rich text":
                ws.Cell("C2").CreateRichText().ClearText().AddText("5");
                break;
            case "inserted data":
                ws.Cell("C2").InsertData(new[] { 5 });
                break;
        }

        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        Assert.AreEqual("5", ws.Cell("C2").GetString());
        AssertBlank(ws, "C3");
    }

    [Test]
    public void Merged_range_blocks_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Range("C3:D3").Merge();
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        AssertBlank(ws, "C2", "C3");

        ws.Range("C3:D3").Unmerge();
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Range("C3:D3").Merge();
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        ws.Cell("C3").Clear(XLClearOptions.MergedRanges);
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void New_merged_range_removes_block_of_intersected_merged_range()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Range("C3:D3").Merge();
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);

        ws.Range("D3:E3").Merge();
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Remove_from_collection_of_merged_ranges_allows_spill(bool removeAll)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Range("C3:D3").Merge();
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);

        if (removeAll)
            ws.MergedRanges.RemoveAll();
        else
            ws.MergedRanges.Remove(ws.MergedRanges.Single());

        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Expanded_table_blocks_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("D1").Value = "Header";
        ws.Cell("D2").Value = 1;
        var table = ws.Range("D1:D2").CreateTable();
        ws.Cell("C4").SetDynamicFormulaA1("{1,2}");
        AssertValues(ws, "C4:D4", 1, 2);

        // The new rows move the cells below the table, but not the formula in the other column.
        table.InsertRowsBelow(2);
        Assert.AreEqual(XLError.Spill, ws.Cell("C4").Value);
    }

    [Test]
    public void Table_blocks_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("D3").Value = "Header";
        var table = ws.Range("D3:D4").CreateTable();
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3*{1,1}");
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);

        ws.Cell("F1").Value = "Header 2";
        table.Resize("F1:F2");
        ws.Cell("D3").Clear();
        AssertValues(ws, "C1:D3", 1, 1, 2, 2, 3, 3);

        table.Resize("F1:G2");
        ws.Cell("E1").SetDynamicFormulaA1("{1,2}");
        Assert.AreEqual(XLError.Spill, ws.Cell("E1").Value);

        ws.Tables.Remove(table.Name);
        ws.Range("F1:G2").Clear();
        AssertValues(ws, "E1:F1", 1, 2);
    }

    [Test]
    public void Deleted_table_blocks_no_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("E1").InsertData(new[] { new object[] { "a", "b" }, new object[] { 1, 2 } });
        ws.Range("E1:F2").CreateTable();
        ws.Range("E1:F2").Delete(XLShiftDeletedCells.ShiftCellsUp);
        Assert.IsEmpty(ws.Tables);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Blank_cells_of_table_block_spill()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("D1").Value = "Header";
        var table = ws.Range("D1:D3").CreateTable();
        ws.Cell("C2").SetDynamicFormulaA1("{1,2}");
        Assert.AreEqual(XLError.Spill, ws.Cell("C2").Value);
        AssertBlank(ws, "D2");

        ws.Tables.Remove(table.Name);
        AssertValues(ws, "C2:D2", 1, 2);

        // A new table over the spill range removes the spill.
        ws.Range("D1:D3").CreateTable();
        Assert.AreEqual(XLError.Spill, ws.Cell("C2").Value);
        AssertBlank(ws, "D2");
    }

    [Test]
    public void Delete_of_row_with_merged_range_allows_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2);
        ws.Range("C2:D2").Merge();
        ws.Cell("C1").SetDynamicFormulaA1("$A$1:$A$2");
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);

        ws.Range("C2:D2").Delete(XLShiftDeletedCells.ShiftCellsUp);
        AssertValues(ws, "C1:C2", 1, 2);
    }

    [Test]
    public void Spill_out_of_sheet_is_spill_error()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        var lastRow = ws.Cell(XLHelper.MaxRowNumber - 1, 3).SetDynamicFormulaA1("A1:A3");
        var lastColumn = ws.Cell(1, XLHelper.MaxColumnNumber).SetDynamicFormulaA1("{1,2}");
        Assert.AreEqual(XLError.Spill, lastRow.Value);
        Assert.AreEqual(XLError.Spill, lastColumn.Value);
    }

    [Test]
    public void Spill_with_too_many_cells_is_spill_error()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("Sheet2!A:Q");
        wb.AddWorksheet("Sheet2");
        Assert.AreEqual(XLError.Spill, ws.Cell("A1").Value);
    }

    [Test]
    public void Second_formula_cannot_use_cells_of_first_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("B3").SetDynamicFormulaA1("{7,8}");
        AssertValues(ws, "C1:C3", 1, 2, 3);
        Assert.AreEqual(XLError.Spill, ws.Cell("B3").Value);

        // The first formula frees the cell in the same calculation.
        ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
        AssertValues(ws, "C1:C2", 1, 2);
        AssertValues(ws, "B3:C3", 7, 8);
    }

    #endregion

    #region Dependencies

    [Test]
    public void New_size_of_spill_calculates_dependents()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3, 4);
        ws.Cell("B1").Value = 2;

        // The dependent formulas are before the dynamic formula in the calculation chain.
        ws.Cell("E1").FormulaA1 = "SUM(C1:C10)";
        ws.Cell("E2").FormulaA1 = "C4+1";
        ws.Cell("C1").SetDynamicFormulaA1("CHOOSE(B1,A1,A1:A3,A1:A4)");
        Assert.AreEqual(6, ws.Cell("E1").Value);
        Assert.AreEqual(1, ws.Cell("E2").Value);

        ws.Cell("B1").Value = 3;
        Assert.AreEqual(10, ws.Cell("E1").Value);
        Assert.AreEqual(5, ws.Cell("E2").Value);

        ws.Cell("B1").Value = 1;
        Assert.AreEqual(1, ws.Cell("E1").Value);
        Assert.AreEqual(1, ws.Cell("E2").Value);
    }

    [Test]
    public void Read_of_formula_calculates_spill_into_its_precedents()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("B1").Value = 1;
        ws.Cell("E1").FormulaA1 = "C3+1";
        Assert.AreEqual(1, ws.Cell("E1").Value);

        ws.Cell("C1").SetDynamicFormulaA1("CHOOSE(B1,A1,A1:A3)");
        Assert.AreEqual(1, ws.Cell("E1").Value);

        ws.Cell("B1").Value = 2;
        Assert.AreEqual(4, ws.Cell("E1").Value);
    }

    [Test]
    public void New_dynamic_formula_calculates_formula_that_reads_spill_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("E1").FormulaA1 = "C3+1";
        Assert.AreEqual(1, ws.Cell("E1").Value);

        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ((XLCell)ws.Cell("E1")).Evaluate(false);
        Assert.AreEqual(4, ws.Cell("E1").CachedValue);
    }

    [Test]
    public void Chain_of_dynamic_formulas_uses_final_sizes()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("G1").SetDynamicFormulaA1("E1#+1");
        ws.Cell("E1").SetDynamicFormulaA1("C1#*2");
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "G1:G3", 3, 5, 7);

        ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
        AssertValues(ws, "G1:G2", 3, 5);
        AssertBlank(ws, "G3", "E3", "C3");
    }

    [Test]
    public void Formula_that_reads_own_spill_range_is_cycle()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("C1").SetDynamicFormulaA1("C2:C4");
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("C1").Value);

        var failed = new List<IXLCell>();
        wb.RecalculateAllFormulas(failed);
        CollectionAssert.AreEqual(new[] { "C1" }, failed.Select(x => x.Address.ToString()));
    }

    [Test]
    public void Number_of_changes_of_spill_range_has_limit()
    {
        var passes = new SpillPasses(1);
        var formula = XLCellFormula.DynamicA1("{1;2}");
        var point = new SheetPoint("Sheet1", new Point(1, 1));
        for (var i = 0; i < 12; ++i)
            passes.CountRangeChange(formula);

        Assert.DoesNotThrow(() => passes.ThrowIfInCycle(formula, point));
        passes.CountRangeChange(formula);
        Assert.That(() => passes.ThrowIfInCycle(formula, point), Throws.InvalidOperationException.With.Message.Contains("Sheet1!A1 is part of a cycle"));
    }

    [Test]
    public void Spill_range_that_never_stops_changing_is_cycle()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);

        // With a spill, C3 is not empty, so the result is one cell. Then C3 is empty, so the result spills.
        ws.Cell("C1").SetDynamicFormulaA1("IF(E1=0,A1:A3,A1)");
        ws.Cell("E1").FormulaA1 = "COUNT(C3)";
        ws.Cell("F1").FormulaA1 = "1+1";
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("C1").Value);

        var failed = new List<IXLCell>();
        wb.RecalculateAllFormulas(failed);
        Assert.AreEqual(1, failed.Count);
        Assert.AreEqual(2, ws.Cell("F1").CachedValue);
    }

    [TestCase("absolute", 1, 2, 3)]
    [TestCase("absolute*2", 2, 4, 6)]
    [TestCase("SUM(absolute)", 6)]
    public void Name_calculates_function_for_each_item(string formula, params int[] expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, -1, -2, -3);
        wb.DefinedNames.Add("absolute", "ABS(Sheet1!$A$1:$A$3)");
        ws.Cell("C1").SetDynamicFormulaA1(formula);
        AssertValues(ws, $"C1:C{expected.Length}", expected);

        ws.Range($"E1:E{expected.Length}").FormulaArrayA1 = formula;
        AssertValues(ws, $"E1:E{expected.Length}", expected);
    }

    [Test]
    public void Table_over_spill_range_has_names_of_its_header_cells()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("C1").SetDynamicFormulaA1("{\"a\",\"b\";1,2}");
            Assert.AreEqual("b", ws.Cell("D1").Value);

            var table = ws.Range("C1:D2").CreateTable();
            CollectionAssert.AreEqual(new[] { "a", "Column2" }, table.Fields.Select(x => x.Name));
            Assert.IsFalse(ws.Cell("C1").HasFormula);
            Assert.AreEqual("a", ws.Cell("C1").Value);
            Assert.AreEqual("Column2", ws.Cell("D1").Value);
            AssertBlank(ws, "C2", "D2");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        CollectionAssert.AreEqual(new[] { "a", "Column2" }, loaded.Worksheet(1).Tables.Single().Fields.Select(x => x.Name));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Load_without_values_calculates_dependent_before_formula(bool recalculate)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, 1, 2, 3);
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            ws.Cell("B1").FormulaA1 = "C2+1";
            ws.Cell("B2").FormulaA1 = "SUM(C2:C3)";
            AssertValues(ws, "C1:C3", 1, 2, 3);
            wb.SaveAs(stream, validate: true);
        }

        using var loaded = new XLWorkbook(stream, new ClosedXML.Excel.LoadOptions { RecalculateAllFormulas = recalculate });
        AssertValues(loaded.Worksheet(1), "B1:B2", 3, 5);
        AssertValues(loaded.Worksheet(1), "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Copy_in_own_spill_range_keeps_values()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3, 4);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A4");
        AssertValues(ws, "C1:C4", 1, 2, 3, 4);
        ws.Range("C2:C3").CopyTo(ws.Cell("C3"));
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);
        AssertBlank(ws, "C2");
        AssertValues(ws, "C3:C4", 2, 3);

        var rows = CreateSheet(wb, 1, 2, 3);
        rows.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(rows, "C1:C3", 1, 2, 3);
        rows.Row(2).CopyTo(rows.Row(3));
        Assert.AreEqual(XLError.Spill, rows.Cell("C1").Value);
        Assert.AreEqual(2, rows.Cell("A3").Value);
        Assert.AreEqual(2, rows.Cell("C3").Value);

        var columns = wb.AddWorksheet();
        columns.Cell("C1").SetDynamicFormulaA1("{1,2,3;4,5,6}");
        AssertValues(columns, "C1:E2", 1, 2, 3, 4, 5, 6);
        columns.Column("D").CopyTo(columns.Column("E"));
        Assert.AreEqual(XLError.Spill, columns.Cell("C1").Value);
        AssertValues(columns, "E1:E2", 2, 5);

        // The copy of the formula has its own values.
        var formulas = wb.AddWorksheet();
        formulas.Cell("C1").SetDynamicFormulaA1("{1;2}");
        AssertValues(formulas, "C1:C2", 1, 2);
        formulas.Range("C1:C2").CopyTo(formulas.Cell("C2"));
        Assert.AreEqual(XLError.Spill, formulas.Cell("C1").Value);
    }

    [Test]
    public void Pivot_cache_has_one_item_for_errors_with_same_text_in_file()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = "Name";
            ws.Cell("A2").Value = XLError.Spill;
            ws.Cell("A3").Value = XLError.Calculation;
            ws.Cell("A4").Value = XLError.IncompatibleValue;
            ws.Cell("B1").InsertData(new object[] { "Number", 1, 2, 3 });
            var pivot = wb.AddWorksheet().PivotTables.Add("Pivot", wb.Worksheet(2).Cell("A1"), ws.Range("A1:B4"));
            pivot.RowLabels.Add("Name");
            pivot.Values.Add("Number");
            wb.SaveAs(stream, validate: true);
        }

        var items = ReadPart(stream, "pivotCache/pivotCacheDefinition").Descendants(MainNs + "sharedItems").First().Elements();
        CollectionAssert.AreEqual(new[] { "#VALUE!" }, items.Select(x => x.Attribute("v")?.Value));
    }

    [Test]
    public void Rejected_table_keeps_dynamic_formula_of_header()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("D1").InsertData(new object[] { "x", 1 });
        ws.Range("D1:E3").CreateTable("Data");
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.Throws<InvalidOperationException>(() => ws.Range("C1:D3").CreateTable());
        Assert.Throws<ArgumentException>(() => ws.Range("C1:C3").CreateTable("Data"));
        Assert.IsTrue(ws.Cell("C1").HasDynamicFormula);
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Inserted_data_replaces_dynamic_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("{1,2}");
        AssertValues(ws, "C1:D1", 1, 2);
        var table = ws.Cell("C1").InsertTable(new[] { new { A = 1, B = 2 } });
        CollectionAssert.AreEqual(new[] { "A", "B" }, table.Fields.Select(x => x.Name));
        Assert.IsFalse(ws.Cell("C1").HasFormula);
        Assert.IsTrue(((XLCell)ws.Cell("C1")).ShareString);

        ws.Cell("G1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "G1:G3", 1, 2, 3);
        ws.Cell("G2").InsertData(new[] { 9 });
        wb.RecalculateAllFormulas();
        Assert.AreEqual(XLError.Spill, ws.Cell("G1").Value);
        Assert.AreEqual(9, ws.Cell("G2").Value);
        AssertBlank(ws, "G3");
    }

    [TestCase("SUM(_xlfn.ANCHORARRAY(C1),T['[a])", "SUM(C1#,T['[a])")]
    [TestCase("SUM(T[it''s],_xlfn.ANCHORARRAY(C1))", "SUM(T[it''s],C1#)")]
    [TestCase("SUM(T[5\" pipe],_xlfn.ANCHORARRAY(C1))", "SUM(T[5\" pipe],C1#)")]
    [TestCase("_xlfn.ANCHORARRAY('[1]a b'!$A$1)&\"it's\"&_xlfn.anchorarray(x.y)", "'[1]a b'!$A$1#&\"it's\"&x.y#")]
    [TestCase("\"\"\"_xlfn.ANCHORARRAY(C1)\"&_xlfn.ANCHORARRAY(C1)", "\"\"\"_xlfn.ANCHORARRAY(C1)\"&C1#")]
    [TestCase("a_xlfn.ANCHORARRAY(C1)", "a_xlfn.ANCHORARRAY(C1)")]
    [TestCase("_xlfn.ANCHORARRAY(C1", "_xlfn.ANCHORARRAY(C1")]
    [TestCase("_xlfn.ANCHORARRAY(C1)+", "_xlfn.ANCHORARRAY(C1)+")] // The text is not a formula
    [TestCase("_xlfn.ANCHORARRAY(C1)&T['", "_xlfn.ANCHORARRAY(C1)&T['")]
    [TestCase("_xlfn.ANCHORARRAY(C1)&\"", "_xlfn.ANCHORARRAY(C1)&\"")]
    public void Load_finds_function_of_spill_operator(string formula, string expected)
    {
        Assert.AreEqual(expected, FormulaTransformation.RestoreSpillOperator(formula));
    }

    [Test]
    public void Load_reads_long_text_of_apostrophes_one_time()
    {
        // A search from each apostrophe to the end would need minutes.
        var formula = "_xlfn.ANCHORARRAY(A1)&" + new string('\'', 1_000_001);
        Assert.AreEqual(formula, FormulaTransformation.RestoreSpillOperator(formula));
    }

    [Test]
    public void Load_calculates_formula_whose_range_has_cells_without_value()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateSheet(wb, 1, 2, 3).Cell("C1").SetDynamicFormulaA1("A1:A3");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        ChangeSheet(stream, xml => xml.Replace("C1:C3", "C1:K1048576"));
        using var loaded = new XLWorkbook(stream);
        var ws = loaded.Worksheet(1);
        AssertValues(ws, "C1:C3", 1, 2, 3);
        Assert.AreEqual("C1:C3", ws.Cell("C1").FormulaReference!.ToString());
    }

    [Test]
    public void Read_of_blank_cell_does_not_fail_for_other_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("E1").SetDynamicFormulaA1("E2:E4");
        ws.Cell("G1").FormulaA1 = "G1";

        AssertBlank(ws, "H1");
        Assert.AreEqual(3, ws.Cell("C3").Value);
        Assert.AreEqual(6, ws.Evaluate("SUM(C1:C3)"));
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("E1").Value);
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("G1").Value);
    }

    [Test]
    public void Failed_formula_with_spill_fails_read_of_spill_cell()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Cell("A3").FormulaA1 = "C1";
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("C3").Value);
    }

    [TestCase("array formula")]
    [TestCase("dynamic formula")]
    public void Read_of_blank_cell_keeps_dependents_of_failed_formula_dirty(string failure)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Range("D1:D3").FormulaArrayA1 = "A1:A3";
        ws.Cell("E1").FormulaA1 = failure == "array formula" ? "D3+1" : "C3+1";
        Assert.AreEqual(4, ws.Cell("E1").Value);

        ws.Cell("A3").FormulaA1 = failure == "array formula" ? "D1" : "C1";
        AssertBlank(ws, "H1");
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("E1").Value);
    }

    [Test]
    public void Evaluated_expression_reads_spill_range()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(6, ws.Evaluate("SUM(C1:C10)"));
        Assert.AreEqual(6, ws.Evaluate("SUM(C1#)"));

        ws.Cell("A3").Value = 10;
        Assert.AreEqual(10, ws.Evaluate("C3"));
        Assert.AreEqual(3, ((XLWorksheet)ws).Evaluate("ROWS(C1#)"));
    }

    [Test]
    public void Calculation_of_one_sheet_uses_values_of_other_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").SetDynamicFormulaA1("Sheet1!C1#*2");
        AssertValues(other, "A1:A3", 2, 4, 6);

        ws.Cell("A3").Value = 10;
        other.RecalculateAllFormulas();
        Assert.AreEqual(6, other.Cell("A3").CachedValue);

        wb.RecalculateAllFormulas();
        AssertValues(other, "A1:A3", 2, 4, 20);
    }

    [Test]
    public void Calculation_of_one_sheet_with_name_uses_values_of_other_sheet()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("D1").FormulaA1 = "A1+1";
        wb.DefinedNames.Add("spill", "Sheet1!$C$1#");
        wb.DefinedNames.Add("sum", "Sheet1!$D$1+1");
        var other = wb.AddWorksheet("Other");
        other.Cell("A1").FormulaA1 = "SUM(spill)";
        other.Cell("A2").FormulaA1 = "sum";
        other.RecalculateAllFormulas();
        Assert.AreEqual(0, other.Cell("A1").CachedValue);
        Assert.AreEqual(1, other.Cell("A2").CachedValue);

        wb.RecalculateAllFormulas();
        Assert.AreEqual(6, other.Cell("A1").CachedValue);
        Assert.AreEqual(3, other.Cell("A2").CachedValue);
    }

    [Test]
    public void Evaluated_name_calculates_dirty_cells()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        wb.DefinedNames.Add("sum", "Sheet1!$D$1+1");
        ws.Cell("D1").FormulaA1 = "A1+1";
        ws.Cell("E1").FormulaA1 = "sum";
        Assert.AreEqual(3, ws.Evaluate("sum"));
        Assert.AreEqual(3, ws.Cell("E1").Value);

        ws.Cell("C1").SetDynamicFormulaA1("SUM(C1:C3)");
        wb.DefinedNames.Add("spill", "Sheet1!$C$1#");
        Assert.Throws<InvalidOperationException>(() => ws.Evaluate("SUM(spill)"));
    }

    [Test]
    public void Records_have_each_formula_once()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("E1").FormulaA1 = "SUM(C1:C5)+\"1\"";
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3+\"1\"");

        var failed = new List<IXLCell>();
        var records = new List<XLCalculationRecord>();
        wb.RecalculateAllFormulas(failed, records);

        CollectionAssert.IsEmpty(failed);
        CollectionAssert.AreEquivalent(new[] { "C1", "E1" }, records.Select(x => x.Cell.Address.ToString()));
        Assert.AreEqual(10, ws.Cell("E1").CachedValue);
    }

    #endregion

    #region Spill range operator

    [TestCase("SUM(C1#)", 6)]
    [TestCase("SUM(_xlfn.ANCHORARRAY(C1))", 6)]
    [TestCase("ROWS($C$1#)", 3)]
    [TestCase("SUM(Sheet1!C1#)", 6)]
    [TestCase("SUM(C1#:D1)", 16)]
    [TestCase("SUM(C1# C3:C9)", 3)]
    [TestCase("SUM(spill:D1)", 16)]
    [TestCase("SUM(spill C3:C9)", 3)]
    [TestCase("SUM(anchor#)", 6)]
    [TestCase("SUM(spill)", 6)]
    [TestCase("SUM(INDIRECT(\"C1#\"))", 6)]
    [TestCase("SUM(INDEX(C1#,2))", 2)]
    public void Operator_gives_spill_range(string formula, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("D3").Value = 10;
        wb.DefinedNames.Add("anchor", "Sheet1!$C$1");
        wb.DefinedNames.Add("spill", "Sheet1!$C$1#");
        ws.Cell("F1").FormulaA1 = formula;
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(expected, ws.Cell("F1").Value);

        // The operator also gives the new range after a change of the size.
        ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
        _ = ws.Cell("F1").Value;
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(expected, ws.Cell("F1").Value);
    }

    [TestCase("SUMIF(C1#,\">0\",D1)")]
    [TestCase("SUMIF(_xlfn.ANCHORARRAY(C1),\">0\",D1)")]
    [TestCase("SUMIF(spill,\">0\",D1)")]
    public void Sum_range_of_sumif_has_size_of_spill_range(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("D1").InsertData(new[] { 10, 20, 30 });
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        wb.DefinedNames.Add("spill", "Sheet1!$C$1#");
        ws.Cell("F1").FormulaA1 = formula;
        Assert.AreEqual(60, ws.Cell("F1").Value);

        ws.Cell("D3").Value = 100;
        Assert.AreEqual(130, ws.Cell("F1").Value);
    }

    [TestCase("SUM(A1#)")] // A value
    [TestCase("SUM(D1#)")] // A legacy formula
    [TestCase("SUM(C2#)")] // A spill cell without the formula
    [TestCase("SUM(ANCHORARRAY(C1:C2))")]
    [TestCase("SUM(ANCHORARRAY(1))")]
    public void Operator_on_other_cell_is_reference_error(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("D1").FormulaA1 = "A1:A3";
        ws.Cell("F1").FormulaA1 = formula;
        Assert.AreEqual(XLError.CellReference, ws.Cell("F1").Value);
    }

    [Test]
    public void Operator_keeps_error_of_operand()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("F1").FormulaA1 = "ANCHORARRAY(NA())";
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("F1").Value);
    }

    // The operator needs a cell, and the last column or row of a range is not a cell.
    [TestCase("SUM(A:C#)")]
    [TestCase("SUM(1:3#)")]
    public void Spill_range_of_columns_or_rows_throws(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("F1").FormulaA1 = formula;

        Assert.Throws<ExpressionParseException>(() => _ = ws.Cell("F1").Value);
        Assert.AreEqual(formula, ws.Cell("F1").FormulaA1);
    }

    [TestCase("SUM(C1#:D1)", "SUM(_xlfn.ANCHORARRAY(C1):D1)", 16)]
    [TestCase("SUM(D1:C1#)", "SUM(D1:_xlfn.ANCHORARRAY(C1))", 16)]
    [TestCase("SUM(C1# C3:C9)", "SUM(_xlfn.ANCHORARRAY(C1) C3:C9)", 3)]
    [TestCase("SUM('My sheet''s'!$C$1#)", "SUM(_xlfn.ANCHORARRAY('My sheet''s'!$C$1))", 6)]
    [TestCase("SUM(anchor#)", "SUM(_xlfn.ANCHORARRAY(anchor))", 6)]
    [TestCase("LEN(\"_xlfn.ANCHORARRAY(C1)\")+SUM(C1#)", "LEN(\"_xlfn.ANCHORARRAY(C1)\")+SUM(_xlfn.ANCHORARRAY(C1))", 27)]
    [TestCase("SUM(C1# , 1)", "SUM(_xlfn.ANCHORARRAY(C1) , 1)", 7)]
    [TestCase("SUM('_xlfn.ANCHORARRAY(C1)'!C1,C1#)", "SUM('_xlfn.ANCHORARRAY(C1)'!C1,_xlfn.ANCHORARRAY(C1))", 13)]
    [TestCase("IFERROR(_xlfn.ANCHORARRAY(1),5)", "IFERROR(_xlfn.ANCHORARRAY(1),5)", 5)]
    [TestCase("SUM(_xlfn.ANCHORARRAY(INDIRECT(\"C1\")))", "SUM(_xlfn.ANCHORARRAY(INDIRECT(\"C1\")))", 6)]
    public void Loaded_formula_has_operator(string formula, string fileFormula, double expected)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, 1, 2, 3);
            wb.AddWorksheet("_xlfn.ANCHORARRAY(C1)").Cell("C1").Value = 7;
            ws.Name = "My sheet's";
            wb.DefinedNames.Add("anchor", "'My sheet''s'!$C$1");
            ws.Cell("D3").Value = 10;
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            ws.Cell("F1").FormulaA1 = formula;
            wb.SaveAs(stream);
        }

        Assert.AreEqual(fileFormula, ReadCells(stream)["F1"].Element(MainNs + "f")?.Value);

        using var loaded = new XLWorkbook(stream);
        var cell = loaded.Worksheet(1).Cell("F1");
        Assert.AreEqual(formula, cell.FormulaA1);
        Assert.AreEqual(expected, cell.Value);
    }

    [Test]
    public void Table_formulas_have_function_form_in_file()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("H1").SetDynamicFormulaA1("{1;2;3}");
            ws.Cell("A1").InsertData(new object[] { ("A", "B", "C", "D"), (1, 0, 0, 0), (2, 0, 0, 0) });
            var table = ws.Range("A1:D3").CreateTable("Data");
            table.SetShowTotalsRow();
            ws.Cell("B2").FormulaA1 = "SUM($H$1#)+A2";
            ws.Cell("B3").FormulaA1 = "SUM($H$1#)+A3";
            ws.Cell("C2").SetDynamicFormulaA1("@A2*3");
            ws.Cell("C3").SetDynamicFormulaA1("@A3*3");
            table.Field("B").TotalsRowFormulaA1 = "MAX($H$1#)";
            table.Field("C").TotalsRowFunction = XLTotalsRowFunction.Custom;
            ws.Cell("C4").SetDynamicFormulaA1("@A2+MIN($H$1#)");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        AssertTableFormulas();

        // The load reads the function form and the second save writes it again.
        using (var wb = new XLWorkbook(stream))
        {
            var ws = wb.Worksheet(1);
            Assert.AreEqual("SUM($H$1#)+A2", ws.Cell("B2").FormulaA1);
            Assert.AreEqual("MAX($H$1#)", ws.Table("Data").Field("B").TotalsRowFormulaA1);
            Assert.IsFalse(ws.Cell("B4").HasDynamicFormula);
            Assert.IsTrue(ws.Cell("C4").HasDynamicFormula);
            AssertValues(ws, "B2:B4", 7, 8, 3);
            AssertValues(ws, "C2:C4", 3, 6, 2);
            wb.Save(validate: true);
        }

        AssertTableFormulas();

        void AssertTableFormulas()
        {
            var columns = ReadPart(stream, "xl/tables/table").Descendants(MainNs + "tableColumn").ToList();
            var calculated = columns.Select(x => x.Element(MainNs + "calculatedColumnFormula")).ToList();
            var totals = columns.Select(x => x.Element(MainNs + "totalsRowFormula")).ToList();
            Assert.AreEqual("SUM(_xlfn.ANCHORARRAY($H$1))+A2", calculated[1]?.Value);
            Assert.IsNull(calculated[1]?.Attribute("array"));
            Assert.AreEqual("_xlfn.SINGLE(A2)*3", calculated[2]?.Value);
            Assert.AreEqual("1", calculated[2]?.Attribute("array")?.Value);
            Assert.AreEqual("MAX(_xlfn.ANCHORARRAY($H$1))", totals[1]?.Value);
            Assert.IsNull(totals[1]?.Attribute("array"));
            Assert.AreEqual("_xlfn.SINGLE(A2)+MIN(_xlfn.ANCHORARRAY($H$1))", totals[2]?.Value);
            Assert.AreEqual("1", totals[2]?.Attribute("array")?.Value);
        }
    }

    [Test]
    public void Workbook_expression_reads_spill_range()
    {
        using var wb = new XLWorkbook();
        CreateSheet(wb, 1, 2, 3).Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(5, wb.Evaluate("SUM(Sheet1!C2:C3)"));
    }

    [Test]
    public void Operators_have_function_form_in_file()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, 1, 2, 3);
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            ws.Cell("F1").FormulaA1 = "SUM(C1#,CONCAT(C1#))";
            ws.Cell("F2").SetDynamicFormulaA1("@A1:A3+C1#");
            ws.Cell("F6").FormulaA1 = "@A1:A9*2";
            ws.Cell("H1").FormulaA1 = "LEN(\"C1#\")+#REF!";
            ws.Cell("H2").FormulaA1 = "1+";
            ws.Cell("H3").FormulaA1 = "C1#+";
            ws.Cell("H4").FormulaA1 = "-C1#%";
            wb.DefinedNames.Add("spill", "Sheet1!$C$1#");
            ws.DefinedNames.Add("sheetSpill", "=Sheet1!$C$1#");
            ws.Cell("I1").CreateDataValidation().List("C1#");
            ws.Cell("I6").CreateDataValidation().List("=C1#");
            wb.AddWorksheet("Sheet2");
            ws.Cell("I5").CreateDataValidation().WholeNumber.Between("Sheet2!A1", "MAX(C1#)");
            ws.Cell("I2").AddConditionalFormat().WhenIsTrue("SUM(C1#)>1").Font.SetBold();
            ws.Cell("I3").AddConditionalFormat().ColorScale()
                .LowestValue(XLColor.Red).HighestValue(XLColor.Green);
            ws.Cell("I4").AddConditionalFormat().ColorScale()
                .Minimum(XLCFContentType.Formula, "MIN(C1#)", XLColor.Red)
                .Maximum(XLCFContentType.Number, "5", XLColor.Green);
            Assert.AreEqual("SUM(C1#,_xlfn.CONCAT(C1#))", ws.Cell("F1").FormulaA1);
            wb.SaveAs(stream);
        }

        var cells = ReadCells(stream);
        Assert.AreEqual("SUM(_xlfn.ANCHORARRAY(C1),_xlfn.CONCAT(_xlfn.ANCHORARRAY(C1)))", cells["F1"].Element(MainNs + "f")?.Value);
        Assert.AreEqual("_xlfn.SINGLE(A1:A3)+_xlfn.ANCHORARRAY(C1)", cells["F2"].Element(MainNs + "f")?.Value);
        Assert.AreEqual("_xlfn.SINGLE(A1:A9)*2", cells["F6"].Element(MainNs + "f")?.Value);
        Assert.AreEqual("LEN(\"C1#\")+#REF!", cells["H1"].Element(MainNs + "f")?.Value);
        Assert.AreEqual("1+", cells["H2"].Element(MainNs + "f")?.Value);
        Assert.AreEqual("C1#+", cells["H3"].Element(MainNs + "f")?.Value);
        Assert.AreEqual("-_xlfn.ANCHORARRAY(C1)%", cells["H4"].Element(MainNs + "f")?.Value);
        var sheet = ReadPart(stream, "xl/worksheets/sheet1.xml");
        CollectionAssert.AreEquivalent(
            new[] { "_xlfn.ANCHORARRAY(C1)", "=_xlfn.ANCHORARRAY(C1)" },
            sheet.Descendants(MainNs + "formula1").Select(x => x.Value));
        Assert.AreEqual("SUM(_xlfn.ANCHORARRAY(C1))>1", sheet.Descendants(MainNs + "formula").Single().Value);
        CollectionAssert.AreEqual(
            new[] { "MIN(_xlfn.ANCHORARRAY(C1))", "5" },
            sheet.Descendants(MainNs + "cfvo").Select(x => x.Attribute("val")?.Value).Where(x => x is not null));
        var names = ReadPart(stream, "xl/workbook.xml").Descendants(MainNs + "definedName").ToDictionary(x => x.Attribute("name")!.Value, x => x.Value);
        Assert.AreEqual("_xlfn.ANCHORARRAY(Sheet1!$C$1)", names["spill"]);
        Assert.AreEqual("_xlfn.ANCHORARRAY(Sheet1!$C$1)", names["sheetSpill"]);

        XNamespace excel = "http://schemas.microsoft.com/office/excel/2006/main";
        CollectionAssert.AreEqual(new[] { "Sheet2!A1", "MAX(_xlfn.ANCHORARRAY(C1))" }, sheet.Descendants(excel + "f").Select(x => x.Value));

        using var loaded = new XLWorkbook(stream);
        var loadedSheet = loaded.Worksheet(1);
        Assert.AreEqual("SUM(C1#,_xlfn.CONCAT(C1#))", loadedSheet.Cell("F1").FormulaA1);
        Assert.AreEqual("_xlfn.SINGLE(A1:A3)+C1#", loadedSheet.Cell("F2").FormulaA1);
        Assert.AreEqual("C1#", loadedSheet.Cell("I1").GetDataValidation().MinValue);
        Assert.AreEqual("MAX(C1#)", loadedSheet.Cell("I5").GetDataValidation().MaxValue);
        Assert.IsTrue(loadedSheet.ConditionalFormats.Any(x => x.Values.Values.Any(v => v?.Value == "SUM(C1#)>1")));
        Assert.IsTrue(loadedSheet.ConditionalFormats.Any(x => x.Values.Values.Any(v => v?.Value == "MIN(C1#)")));
        Assert.AreEqual("Sheet1!$C$1#", loaded.DefinedName("spill")!.RefersTo);
        Assert.AreEqual("Sheet1!$C$1#", loadedSheet.DefinedNames.Single().RefersTo);
        loaded.Worksheet(1).Cell("H1").FormulaA1 = "SUM(spill)";
        loaded.Worksheet(1).Range("H2:H3").Clear();
        AssertValues(loaded.Worksheet(1), "F2:F4", 3, 4, 5);
        Assert.AreEqual(6, loaded.Worksheet(1).Cell("H1").Value);
    }

    #endregion

    #region Change of the structure

    [Test]
    public void Inserted_row_in_spill_range_keeps_one_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("$A$1:$A$3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Row(2).InsertRowsAbove(1);
        Assert.AreEqual("$A$1:$A$4", ws.Cell("C1").FormulaA1);
        Assert.IsTrue(ws.Cell("C1").HasDynamicFormula);
        AssertValues(ws, "C1:C4", 1, 0, 2, 3);
        AssertBlank(ws, "C5");
    }

    [Test]
    public void Inserted_and_deleted_cells_move_spill_with_formula()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("E1").FormulaA1 = "SUM(C1#)";
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Column(2).InsertColumnsBefore(1);
        AssertValues(ws, "D1:D3", 1, 2, 3);
        AssertBlank(ws, "C1", "C2", "C3");
        Assert.AreEqual(6, ws.Cell("F1").Value);

        ws.Row(1).InsertRowsAbove(2);
        AssertValues(ws, "D3:D5", 1, 2, 3);
        AssertBlank(ws, "D1", "D2", "D6");

        ws.Rows(1, 2).Delete();
        ws.Column(2).Delete();
        AssertValues(ws, "C1:C3", 1, 2, 3);
        Assert.AreEqual(6, ws.Cell("E1").Value);
    }

    [Test]
    public void Deleted_row_of_spill_range_changes_only_source()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Row(2).Delete();
        AssertValues(ws, "C1:C2", 1, 3);
        AssertBlank(ws, "C3");
    }

    [Test]
    public void Deleted_and_cleared_formula_removes_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C2").SetDynamicFormulaA1("$A$1:$A$3");
        AssertValues(ws, "C2:C4", 1, 2, 3);
        ws.Range("C2:C2").Delete(XLShiftDeletedCells.ShiftCellsUp);
        AssertBlank(ws, "C2", "C3", "C4");

        ws.Cell("C2").SetDynamicFormulaA1("$A$1:$A$3");
        AssertValues(ws, "C2:C4", 1, 2, 3);
        ws.Cell("C2").Clear();
        AssertBlank(ws, "C2", "C3", "C4");
    }

    [Test]
    public void Clear_of_spill_cells_spills_again()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);
        ws.Range("C2:C3").Clear();
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Renamed_sheet_keeps_dependencies()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("E1").FormulaA1 = "SUM(C1#)";
        ws.Cell("G2").Value = 1;
        ws.Cell("G1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(6, ws.Cell("E1").Value);
        Assert.AreEqual(XLError.Spill, ws.Cell("G1").Value);

        ws.Name = "Renamed";
        ws.Cell("A2").Value = 20;
        ws.Cell("G2").Value = Blank.Value;
        Assert.AreEqual(24, ws.Cell("E1").Value);
        AssertValues(ws, "G1:G3", 1, 20, 3);
    }

    [Test]
    public void Sort_and_transpose_calculate_dependents()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("F1").FormulaA1 = "A1*10";
        ws.Cell("F2").FormulaA1 = "I2*10";
        ws.Cell("H2").Value = 5;
        ws.Cell("I1").Value = 7;
        Assert.AreEqual(10, ws.Cell("F1").Value);
        Assert.AreEqual(0, ws.Cell("F2").Value);

        ws.Range("A1:A3").Sort(1, XLSortOrder.Descending);
        Assert.AreEqual(30, ws.Cell("F1").Value);

        ws.Range("A1:B1").Clear();
        ws.Cell("A1").Value = 1;
        ws.Cell("B1").Value = 2;
        ws.Range("A1:B1").SortLeftToRight(XLSortOrder.Descending);
        Assert.AreEqual(20, ws.Cell("F1").Value);

        ws.Cell("F2").FormulaA1 = "H2*10";
        Assert.AreEqual(50, ws.Cell("F2").Value);
        ws.Range("H1:I2").Transpose(XLTransposeOptions.ReplaceCells);
        Assert.AreEqual(70, ws.Cell("F2").Value);
    }

    [Test]
    public void Transpose_changes_only_cells_of_range()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("H1").InsertData(new[] { new object[] { 1, 2, 3 }, new object[] { 4, 5, 6 } });
        ws.Cell("A9").Value = "other";
        ws.Range("H1:J2").Transpose(XLTransposeOptions.ReplaceCells);
        AssertValues(ws, "H1:H3", 1, 2, 3);
        AssertValues(ws, "I1:I3", 4, 5, 6);
        Assert.AreEqual("other", ws.Cell("A9").Value);
        AssertBlank(ws, "J1", "J2", "H4");
    }

    [Test]
    public void Sort_that_moves_blocking_value_allows_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        ws.Cell("C3").Value = "x";
        ws.Cell("D3").InsertData(new[] { 3, 1, 2 });
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);

        ws.Range("C3:D5").Sort(2);
        Assert.AreEqual("x", ws.Cell("C5").Value);
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Sorted_rows_move_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 2;
        ws.Cell("A2").Value = 1;
        ws.Cell("B1").SetDynamicFormulaA1("{7,8}");
        AssertValues(ws, "B1:C1", 7, 8);

        ws.Range("A1:C2").Sort("1");
        Assert.IsTrue(ws.Cell("B2").HasDynamicFormula);
        AssertValues(ws, "B2:C2", 7, 8);
        AssertBlank(ws, "B1", "C1");
    }

    #endregion

    #region Copy

    [Test]
    public void Appended_table_row_gets_formula_of_extra_column()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { new object[] { "a", "b", "c", "d" }, new object[] { 1, 2 } });
        var table = ws.Range("A1:D2").CreateTable();
        ws.Range("C2:C2").FormulaArrayA1 = "A2*2";
        ws.Cell("D2").SetDynamicFormulaA1("@A2*3");

        table.AppendData(new[] { new { a = 5, b = 6 } }, propagateExtraColumns: true);
        Assert.AreEqual("A3*2", ws.Cell("C3").FormulaA1);
        Assert.AreEqual(10, ws.Cell("C3").Value);
        Assert.IsTrue(ws.Cell("D3").HasDynamicFormula);
        Assert.AreEqual("@A3*3", ws.Cell("D3").FormulaA1);
    }

    [Test]
    public void Copied_cell_and_range_have_own_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("$A1:$A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        ws.Cell("C1").CopyTo("E1");
        Assert.IsTrue(ws.Cell("E1").HasDynamicFormula);
        AssertValues(ws, "E1:E3", 1, 2, 3);

        ws.Range("C1:C3").CopyTo(ws.Cell("G1"));
        AssertValues(ws, "G1:G3", 1, 2, 3);
        Assert.IsFalse(ws.Cell("G2").HasFormula);

        // Without the formula, the copy has the values.
        ws.Range("C2:C3").CopyTo(ws.Cell("I1"));
        AssertValues(ws, "I1:I2", 2, 3);
        Assert.IsFalse(ws.Cell("I1").HasFormula);
    }

    [Test]
    public void Copied_sheet_has_own_spill()
    {
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2, 3);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        AssertValues(ws, "C1:C3", 1, 2, 3);

        var copy = ws.CopyTo("Copy");
        copy.Cell("A3").Value = 30;
        AssertValues(copy, "C1:C3", 1, 2, 30);
        AssertValues(ws, "C1:C3", 1, 2, 3);
    }

    #endregion

    #region Load and save

    [Test]
    public void Save_and_load_keep_formula_and_values()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { "one", 2, true });
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            ws.Cell("E1").SetDynamicFormulaA1("SUM(A2:A3)");
            ws.Cell("F1").FormulaA1 = "A2";
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        var cells = ReadCells(stream);
        Assert.AreEqual("1", cells["C1"].Attribute("cm")?.Value);
        Assert.AreEqual("1", cells["E1"].Attribute("cm")?.Value);
        Assert.IsNull(cells["C2"].Attribute("cm"));
        Assert.IsNull(cells["F1"].Attribute("cm"));
        var formula = cells["C1"].Element(MainNs + "f");
        Assert.AreEqual("array", formula?.Attribute("t")?.Value);
        Assert.AreEqual("C1:C3", formula?.Attribute("ref")?.Value);
        Assert.AreEqual("one", cells["C1"].Element(MainNs + "v")?.Value);
        Assert.AreEqual("str", cells["C1"].Attribute("t")?.Value);
        Assert.AreEqual("2", cells["C2"].Element(MainNs + "v")?.Value);
        Assert.IsNull(cells["C2"].Element(MainNs + "f"));

        using var loaded = new XLWorkbook(stream);
        var sheet = loaded.Worksheet(1);
        Assert.IsTrue(sheet.Cell("C1").HasDynamicFormula);
        Assert.IsTrue(sheet.Cell("E1").HasDynamicFormula);
        Assert.IsFalse(sheet.Cell("F1").HasDynamicFormula);
        Assert.IsFalse(sheet.Cell("C1").NeedsRecalculation);
        Assert.AreEqual("C1:C3", sheet.Cell("C1").FormulaReference?.ToString());
        Assert.AreEqual(2, sheet.Cell("C2").CachedValue);

        sheet.Cell("A2").Value = 20;
        loaded.RecalculateAllFormulas();
        Assert.AreEqual(20, sheet.Cell("C2").Value);
        sheet.Cell("C3").Value = "block";
        Assert.AreEqual(XLError.Spill, sheet.Cell("C1").Value);
    }

    [Test]
    public void Spill_text_of_saved_file_is_loaded()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { "one", "two" });
            ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual("two", loaded.Worksheet(1).Cell("C2").CachedValue);

        // The second save writes the loaded values again.
        using var secondStream = new MemoryStream();
        loaded.SaveAs(secondStream, validate: true, evaluateFormulae: true);
        Assert.AreEqual("two", ReadCells(secondStream)["C2"].Element(MainNs + "v")?.Value);
    }

    [TestCase("C1:C1048576")] // The next formula is in the range
    [TestCase("C1:R1048576")] // More cells than the limit
    [TestCase("B1:C2")] // The formula is not in the first cell
    public void Loaded_formula_with_incorrect_range_is_calculated(string range)
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, 1, 2);
            ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
            ws.Cell("C5").SetDynamicFormulaA1("A1:A2");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        ChangeSheet(stream, xml => xml.Replace("ref=\"C1:C2\"", $"ref=\"{range}\""));

        using var loaded = new XLWorkbook(stream);
        Assert.IsTrue(loaded.Worksheet(1).Cell("C1").NeedsRecalculation);
        loaded.Worksheet(1).Cell("C2").Clear();
        AssertValues(loaded.Worksheet(1), "C1:C2", 1, 2);
        AssertValues(loaded.Worksheet(1), "C5:C6", 1, 2);
    }

    [Test]
    public void Calculation_removes_value_metadata_of_old_value()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)CreateSheet(wb, 1, 2);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
        AssertValues(ws, "C1:C2", 1, 2);
        ws.Cell("C1").ValueMetaIndex = 1;
        ws.Cell("C2").ValueMetaIndex = 1;

        ws.Cell("A1").Value = 5;
        AssertValues(ws, "C1:C2", 5, 2);
        Assert.IsNull(ws.Cell("C1").ValueMetaIndex);
        Assert.IsNull(ws.Cell("C2").ValueMetaIndex);
    }

    [Test]
    public void Save_without_evaluation_writes_no_spill_value()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, 1, 2, 3);
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            AssertValues(ws, "C1:C3", 1, 2, 3);
            wb.SaveAs(stream, validate: true);
        }

        var cells = ReadCells(stream);
        Assert.IsNull(cells["C1"].Element(MainNs + "v"));
        Assert.IsNull(cells["C2"].Element(MainNs + "v"));

        using var loaded = new XLWorkbook(stream);
        AssertValues(loaded.Worksheet(1), "C1:C3", 1, 2, 3);
    }

    [Test]
    public void Spill_error_has_value_error_in_file()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateSheet(wb, 1, 2, 3);
            ws.Cell("C2").Value = "block";
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        Assert.AreEqual("#VALUE!", ReadCells(stream)["C1"].Element(MainNs + "v")?.Value);

        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual(XLError.Spill, loaded.Worksheet(1).Cell("C1").Value);
    }

    [Test]
    public void Load_keeps_error_value_of_dynamic_formula()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = XLError.NoValueAvailable;
            ws.Cell("C1").SetDynamicFormulaA1("A1");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        // The calculation doesn't have each function of Excel, so it can't replace a value of Excel.
        ChangeSheet(stream, xml => xml.Replace(">A1</", ">UNKNOWN(A1)</"));
        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual("UNKNOWN(A1)", loaded.Worksheet(1).Cell("C1").FormulaA1);
        Assert.AreEqual(XLError.NoValueAvailable, loaded.Worksheet(1).Cell("C1").Value);
    }

    [Test]
    public void Load_keeps_empty_text_of_spill()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("C1").SetDynamicFormulaA1("{1;\"\";3}");
            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        // An unknown function can't replace the values, so the test finds an unwanted calculation.
        ChangeSheet(stream, xml => xml.Replace(">{1;\"\";3}</", ">UNKNOWN()</"));
        using var loaded = new XLWorkbook(stream);
        var ws = loaded.Worksheet(1);
        Assert.AreEqual(1, ws.Cell("C1").Value);
        Assert.AreEqual("", ws.Cell("C2").Value);
        Assert.AreEqual(3, ws.Cell("C3").Value);
    }

    [Test]
    public void Save_with_calculation_chain_has_spill_range()
    {
        using var stream = new MemoryStream();
        using var wb = new XLWorkbook();
        var ws = CreateSheet(wb, 1, 2);
        ws.Cell("C1").SetDynamicFormulaA1("A1:A2");
        wb.SaveAs(stream, new ClosedXML.Excel.SaveOptions { GenerateCalculationChain = true, EvaluateFormulasBeforeSaving = true, ValidatePackage = true });

        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, true);
        using var part = archive.Entries.Single(x => x.Name.StartsWith("calcChain", StringComparison.Ordinal)).Open();
        var points = XDocument.Load(part).Root!.Elements().Select(x => x.Attribute("r")?.Value + x.Attribute("a")?.Value).ToList();
        CollectionAssert.AreEqual(new[] { "C11", "C1", "C2" }, points);
    }

    [Test]
    public void Second_save_uses_property_of_first_save()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("C1").SetDynamicFormulaA1("{1;2}");
            wb.SaveAs(stream, validate: true);
        }

        using (var wb = new XLWorkbook(stream))
        {
            wb.Worksheet(1).Cell("D1").SetDynamicFormulaA1("{1;2}");
            wb.Worksheet(1).Cell("C1").FormulaA1 = "5";
            wb.Save(validate: true);
        }

        var cells = ReadCells(stream);
        Assert.IsNull(cells["C1"].Attribute("cm"));
        Assert.AreEqual("1", cells["D1"].Attribute("cm")?.Value);
        var metadata = ReadMetadata(stream);
        Assert.AreEqual(1, metadata.Element(MainNs + "cellMetadata")?.Elements().Count());
    }

    [Test]
    public void Formula_does_not_use_property_of_collapsed_formula()
    {
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            wb.AddWorksheet().Cell("C1").SetDynamicFormulaA1("{1;2}");
            wb.SaveAs(stream);
        }

        ChangePart(stream, "xl/metadata", xml => xml.Replace("fCollapsed=\"0\"", "fCollapsed=\"1\""));
        using (var wb = new XLWorkbook(stream))
        {
            Assert.IsTrue(wb.Worksheet(1).Cell("C1").HasDynamicFormula);
            wb.Save(validate: true);
        }

        Assert.AreEqual("2", ReadCells(stream)["C1"].Attribute("cm")?.Value);
        XNamespace dynamicArray = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";
        CollectionAssert.AreEqual(
            new[] { "1", "0" },
            ReadMetadata(stream).Descendants(dynamicArray + "dynamicArrayProperties").Select(x => x.Attribute("fCollapsed")?.Value));
    }

    [Test]
    public void Property_is_added_to_metadata_of_other_features()
    {
        using var input = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Other\Cubes\CubeFromRange-Input.xlsx"));
        using var stream = new MemoryStream();
        using (var wb = new XLWorkbook(input))
        {
            wb.AddWorksheet("Dynamic").Cell("A1").SetDynamicFormulaA1("{1;2}");
            wb.SaveAs(stream);
        }

        var metadata = ReadMetadata(stream);
        CollectionAssert.AreEqual(
            new[] { "metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata", "cellMetadata", "valueMetadata" },
            metadata.Elements().Select(x => x.Name.LocalName));
        var record = metadata.Element(MainNs + "cellMetadata")!.Descendants(MainNs + "rc").Single();
        Assert.AreEqual("2", record.Attribute("t")?.Value);
        Assert.AreEqual("0", record.Attribute("v")?.Value);

        using var loaded = new XLWorkbook(stream);
        Assert.IsTrue(loaded.Worksheet("Dynamic").Cell("A1").HasDynamicFormula);
    }

    #endregion

    #region Errors

    [TestCase(XLError.GettingData, "#GETTING_DATA", 8)]
    [TestCase(XLError.Spill, "#SPILL!", 9)]
    [TestCase(XLError.Calculation, "#CALC!", 14)]
    public void Error_has_text_and_type(XLError error, string text, int type)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = error;
        ws.Cell("A2").FormulaA1 = "ERROR.TYPE(A1)";
        ws.Cell("A3").FormulaA1 = $"COUNTIF(A1,\"{text}\")";

        Assert.AreEqual(text, ws.Cell("A1").GetString());
        Assert.AreEqual(type, ws.Cell("A2").Value);
        Assert.AreEqual(1, ws.Cell("A3").Value);
    }

    [TestCase(-1)]
    [TestCase(9)]
    [TestCase(14)]
    public void Unknown_error_is_not_a_value(int error)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => _ = (XLCellValue)(XLError)error);
    }

    #endregion

    private static IXLWorksheet CreateSheet(XLWorkbook wb, params int[] columnA)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(columnA);
        return ws;
    }

    private static void AssertValues(IXLWorksheet ws, string range, params int[] expected)
    {
        CollectionAssert.AreEqual(expected.Select(x => (XLCellValue)x), ws.Range(range).Cells().Select(x => x.Value).ToList());
    }

    private static void AssertBlank(IXLWorksheet ws, params string[] cells)
    {
        foreach (var cell in cells)
            Assert.AreEqual(Blank.Value, ws.Cell(cell).Value, cell);
    }

    private static Dictionary<string, XElement> ReadCells(Stream stream)
    {
        return ReadPart(stream, "xl/worksheets/sheet1.xml")
            .Descendants(MainNs + "c")
            .ToDictionary(x => x.Attribute("r")!.Value);
    }

    private static void ChangeSheet(Stream stream, Func<string, string> change) => ChangePart(stream, "xl/worksheets/sheet1.xml", change);

    private static void ChangePart(Stream stream, string namePrefix, Func<string, string> change)
    {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update, true);
        var entry = archive.Entries.Single(x => x.FullName.StartsWith(namePrefix, StringComparison.Ordinal));
        string xml;
        using (var reader = new StreamReader(entry.Open()))
            xml = reader.ReadToEnd();

        var changedXml = change(xml);
        Assert.AreNotEqual(xml, changedXml);
        using var part = entry.Open();
        part.SetLength(0);
        using var writer = new StreamWriter(part);
        writer.Write(changedXml);
    }

    private static XElement ReadMetadata(Stream stream) => ReadPart(stream, "xl/metadata");

    private static XElement ReadPart(Stream stream, string namePrefix)
    {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, true);
        using var part = archive.Entries.Single(x => x.FullName.StartsWith(namePrefix, StringComparison.Ordinal)).Open();
        return XDocument.Load(part).Root!;
    }
}
