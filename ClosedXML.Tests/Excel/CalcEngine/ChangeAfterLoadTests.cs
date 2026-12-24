using System;
using System.IO;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// A loaded formula keeps the result of the file. A change of a cell must mark the formulas that use the cell as dirty.
/// </summary>
[TestFixture]
[Issue("167")]
public class ChangeAfterLoadTests
{
    [Test]
    public void Change_of_value_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "SUM(A1:A2)";
            ws.Cell("C1").FormulaA1 = "B1*10";
            ws.Cell("D1").FormulaA1 = "5+5";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("D1").SetSavedValue(99);
        ws.Cell("A1").Value = 5;

        Assert.IsTrue(ws.Cell("C1").NeedsRecalculation);
        Assert.IsFalse(ws.Cell("D1").NeedsRecalculation);
        Assert.IsFalse(ws.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(50, ws.Cell("C1").Value);
        Assert.AreEqual(5, ws.Cell("B1").Value);

        // The formula does not depend on the change, so it keeps the value of the file.
        Assert.AreEqual(99, ws.Cell("D1").Value);
    }

    [Test]
    public void Read_without_change_keeps_saved_values()
    {
        using var wb = Load(ws => ws.Cell("B1").FormulaA1 = "1+1");
        var ws = wb.Worksheet(1);
        ws.Cell("B1").SetSavedValue(99);

        Assert.AreEqual(99, ws.Cell("B1").Value);
        Assert.AreEqual(100, ws.Evaluate("B1+1"));
    }

    [Test]
    public void Changes_of_all_areas_calculate_dependents()
    {
        // The engine joins the areas of cells that are next to each other.
        using var wb = Load(ws =>
        {
            for (var row = 1; row <= 6; ++row)
            {
                for (var column = 1; column <= 4; ++column)
                    ws.Cell(row, column).Value = 1;

                ws.Cell(row, 6).FormulaA1 = $"SUM(A{row}:D{row})";
            }

            ws.Cell("G1").FormulaA1 = "SUM(A1:D6)";
            ws.Cell("H1").FormulaA1 = "Second!A1";
            ws.Workbook.AddWorksheet("Second").Cell("A1").Value = 1;
        });
        var ws = wb.Worksheet(1);
        for (var row = 1; row <= 3; ++row)
        {
            for (var column = 1; column <= 3; ++column)
                ws.Cell(row, column).Value = 2;
        }

        ws.Cell("A1").Value = 3;
        ws.Cell("D6").Value = 10;
        ws.Cell("A5").Value = 4;
        wb.Worksheet("Second").Cell("A1").Value = 8;

        Assert.AreEqual(8, ws.Cell("F1").Value);
        Assert.AreEqual(7, ws.Cell("F2").Value);
        Assert.AreEqual(7, ws.Cell("F3").Value);
        Assert.AreEqual(4, ws.Cell("F4").Value);
        Assert.AreEqual(7, ws.Cell("F5").Value);
        Assert.AreEqual(13, ws.Cell("F6").Value);
        Assert.AreEqual(46, ws.Cell("G1").Value);
        Assert.AreEqual(8, ws.Cell("H1").Value);
    }

    [Test]
    public void Change_of_formula_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").FormulaA1 = "1+1";
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").FormulaA1 = "1+2";
        Assert.AreEqual(30, ws.Cell("B1").Value);
    }

    [Test]
    public void Change_before_rename_of_sheet_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        ws.Name = "Renamed";
        Assert.AreEqual(50, ws.Cell("B1").Value);
    }

    [Test]
    public void Clear_and_insert_of_data_calculate_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("A2").Value = 2;
            ws.Cell("B1").FormulaA1 = "SUM(A1:A3)";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Clear();
        Assert.AreEqual(2, ws.Cell("B1").Value);
        ws.Cell("A1").InsertData(new[] { 5, 6, 7 });
        Assert.AreEqual(18, ws.Cell("B1").Value);
    }

    [Test]
    public void Evaluation_of_expression_uses_changed_value()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        Assert.AreEqual(51, ws.Evaluate("B1+1"));
    }

    [Test]
    public void Save_with_evaluation_writes_no_old_value()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        wb.Worksheet(1).Cell("A1").Value = 5;

        using var stream = new MemoryStream();
        wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        using var loaded = new XLWorkbook(stream);
        Assert.AreEqual(50, loaded.Worksheet(1).Cell("B1").Value);
    }

    [Test]
    public void Change_in_workbook_with_unparsable_formula_calculates_dependents([Values] bool recalculateFirst)
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("D1").FormulaA1 = "SUM(";
        ((XLCell)ws.Cell("D1")).Formula!.IsDirty = false;
        ws.Cell("A1").Value = 5;
        if (recalculateFirst)
            wb.RecalculateDirtyFormulas();

        Assert.AreEqual(50, ws.Cell("B1").Value);
    }

    [Test]
    public void Clear_of_range_with_empty_text_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = string.Empty;
            ws.Cell("B1").FormulaA1 = "ISBLANK(A1)";
        });
        var ws = wb.Worksheet(1);
        Assert.AreEqual(false, ws.Cell("B1").Value);

        ws.Range("A1:A2").Clear();

        Assert.AreEqual(true, ws.Cell("B1").Value);
    }

    [Test]
    public void Change_of_spill_cell_calculates_reader_of_spill_range()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
            ws.Cell("E1").FormulaA1 = "SUM(C1#)";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("C2").Value = 100;
        Assert.AreEqual(XLError.Spill, ws.Cell("E1").Value);
    }

    [Test]
    public void Change_of_source_calculates_spill_cell()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
            ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A2").Value = 20;
        Assert.IsTrue(ws.Cell("C2").NeedsRecalculation);
        Assert.AreEqual(20, ws.Cell("C2").Value);
    }

    [Test]
    public void New_workbook_and_workbook_without_formula_keep_no_changes()
    {
        using var newWorkbook = new XLWorkbook();
        newWorkbook.AddWorksheet().Cell("A1").Value = 1;
        Assert.IsFalse(newWorkbook.CalcEngine.HasPendingChanges);

        using var withoutFormula = Load(ws => ws.Cell("A1").Value = 1);
        withoutFormula.Worksheet(1).Cell("A1").Value = 2;
        Assert.IsFalse(withoutFormula.CalcEngine.HasPendingChanges);
    }

    [Test]
    public void Change_calculates_dependents_of_formula_that_is_already_dirty()
    {
        // The recalculation of the sheet marks B1 as dirty before the engine builds the dependency tree.
        using (var wb = LoadTwoSheets())
        {
            var ws = wb.Worksheet(1);
            ws.Cell("A1").Value = 5;
            ws.RecalculateAllFormulas();
            Assert.AreEqual(50, wb.Worksheet("Second").Cell("A1").Value);
            Assert.AreEqual(50, ws.Cell("C1").Value);
        }

        using (var wb = LoadTwoSheets())
        {
            var ws = wb.Worksheet(1);
            ws.Cell("A1").Value = 5;
            ws.Cell("B1").InvalidateFormula();
            Assert.AreEqual(50, ws.Cell("C1").Value);
            Assert.AreEqual(50, wb.Worksheet("Second").Cell("A1").Value);
        }

        static XLWorkbook LoadTwoSheets() => Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
            ws.Cell("C1").FormulaA1 = "B1";
            ws.Workbook.AddWorksheet("Second").Cell("A1").FormulaA1 = $"{ws.Name}!B1";
        });
    }

    [Test]
    public void Change_calculates_dependents_of_formula_that_is_dirty_from_load()
    {
        // The load marks a dynamic array formula with the value #VALUE! as dirty.
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = "text";
            ws.Cell("D1").SetDynamicFormulaA1("A1*2");
            ws.Cell("F1").FormulaA1 = "D1+1";
        });
        var ws = wb.Worksheet(1);
        Assert.IsTrue(ws.Cell("D1").NeedsRecalculation);
        ws.Cell("A1").Value = 5;
        Assert.AreEqual(11, ws.Cell("F1").Value);
    }

    [Test]
    public void Change_before_cycle_marks_each_formula_one_time()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1+1";
            ws.Cell("C1").FormulaA1 = "B1+1";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        ws.Cell("B1").FormulaA1 = "A1+C1";
        Assert.IsTrue(ws.Cell("C1").NeedsRecalculation);
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("C1").Value);
    }

    [Test]
    public void Evaluation_of_workbook_expression_uses_changed_value()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        Assert.AreEqual(51, wb.Evaluate($"{ws.Name}!B1+1"));
    }

    [Test]
    public void Change_after_build_of_tree_calculates_dependents_of_formula_that_is_dirty_from_load()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("D1").FormulaA1 = "A1*2";
            ws.Cell("E1").FormulaA1 = "D1+1";
            ws.Cell("G1").FormulaA1 = "5+5";
        });
        var ws = wb.Worksheet(1);

        // The load does this for a formula without a value.
        ((XLCell)ws.Cell("D1")).Formula!.IsDirty = true;
        ws.Cell("H1").Value = 1;

        // The read builds the tree, but it calculates nothing.
        Assert.AreEqual(10, ws.Cell("G1").Value);
        Assert.IsFalse(wb.CalcEngine.HasPendingChanges);

        ws.Cell("A1").Value = 5;
        Assert.AreEqual(11, ws.Cell("E1").Value);
    }

    [Test]
    public void Delete_of_changed_sheet_keeps_other_changes([Values] bool byName, [Values] bool readBeforeDelete)
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
            ws.Cell("C1").FormulaA1 = "IFERROR(Second!A1,\"deleted\")";
            ws.Workbook.AddWorksheet("Second").Cell("A1").Value = 7;
            ws.Workbook.DefinedNames.Add("Name", "Second!$A$1");
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        wb.Worksheet("Second").Cell("A1").Value = 8;
        if (readBeforeDelete)
            Assert.AreEqual(8, ws.Cell("C1").Value);

        if (byName)
            wb.Worksheets.Delete("Second");
        else
            wb.Worksheets.Delete(2);

        Assert.AreEqual(50, ws.Cell("B1").Value);
        Assert.AreEqual("deleted", ws.Cell("C1").Value);
        Assert.AreEqual("#REF!", wb.DefinedName("Name")!.RefersTo);
    }

    [Test]
    public void Clear_and_dispose_after_a_formula_that_the_parser_cannot_read([Values] bool rows)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "1+1";
        Assert.AreEqual(2, ws.Cell("A1").Value);
        Assert.Catch(() => ws.Cell("B1").FormulaA1 = "SUM(");

        if (rows)
            Assert.DoesNotThrow(() => ws.Rows().Delete());
        else
            Assert.DoesNotThrow(() => ws.Columns().Delete());

        ws.Cell("A1").FormulaA1 = "2+2";
        Assert.AreEqual(4, ws.Cell("A1").Value);
        Assert.Catch(() => ws.Cell("B1").FormulaA1 = "SUM(");
        Assert.DoesNotThrow(wb.Dispose);
    }

    [Test]
    public void Delete_of_all_rows_or_columns_calculates_dependents([Values] bool rows, [Values] bool readBeforeDelete)
    {
        using var wb = Load(ws =>
        {
            ws.Cell("B1").FormulaA1 = "SUM(Second!A1:A3)";
            var second = ws.Workbook.AddWorksheet("Second");
            second.Cell("A1").Value = 7;
            second.Cell("C1").FormulaA1 = "A1*2";
            second.Range("D1:D3").FormulaArrayA1 = "A1:A3*2";
        });
        var ws = wb.Worksheet(1);
        var second = wb.Worksheet("Second");
        if (readBeforeDelete)
        {
            second.Cell("A1").Value = 8;
            Assert.AreEqual(8, ws.Cell("B1").Value);
        }

        if (rows)
            second.Rows().Delete();
        else
            second.Columns().Delete();

        Assert.AreEqual(0, ws.Cell("B1").Value);

        second.Cell("A1").Value = 3;
        second.Cell("C1").FormulaA1 = "A1*3";
        Assert.AreEqual(9, second.Cell("C1").Value);
        Assert.AreEqual(3, ws.Cell("B1").Value);
    }

    [Test]
    public void Delete_of_all_rows_or_columns_keeps_blocked_spill_of_other_sheet_correct([Values] bool rows)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var second = wb.AddWorksheet("Second");
        second.Cell("A1").Value = 1;
        ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
        ws.Cell("C3").Value = "block";
        ws.Cell("C1").SetDynamicFormulaA1("A1:A3");
        Assert.AreEqual(XLError.Spill, ws.Cell("C1").Value);

        if (rows)
            second.Rows().Delete();
        else
            second.Columns().Delete();

        ws.Cell("C3").Clear();
        Assert.AreEqual(1, ws.Cell("C1").Value);
        Assert.AreEqual(3, ws.Cell("C3").Value);
    }

    [Test]
    public void New_rich_text_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 5;
            ws.Cell("B1").FormulaA1 = "ISTEXT(A1)";
        });
        var ws = wb.Worksheet(1);

        ws.Cell("A1").CreateRichText();

        Assert.AreEqual(true, ws.Cell("B1").Value);
    }

    [Test]
    public void Formula_with_missing_sheet_can_be_replaced_after_change()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "IFERROR(Missing!A1,3)";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        Assert.AreEqual(3, ws.Cell("B1").Value);
        ws.Cell("B1").FormulaA1 = "A1*2";
        Assert.AreEqual(10, ws.Cell("B1").Value);
    }

    [Test]
    public void Many_changes_mark_only_formulas_that_use_changed_cells()
    {
        const int rowCount = 3000;
        using var wb = Load(ws =>
        {
            for (var row = 1; row <= rowCount; ++row)
                ws.Cell(row, 1).Value = 1;

            ws.Cell("E1").FormulaA1 = $"SUM(A1:A{rowCount})";
            ws.Cell("E2").FormulaA1 = $"SUM(C1:C{rowCount})";
            ws.Cell("E3").FormulaA1 = $"SUM(B1:B{rowCount})";
            ws.Cell("E4").FormulaA1 = $"C{rowCount + 1}+1";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("E3").SetSavedValue(99);
        ws.Cell("E4").SetSavedValue(98);
        for (var row = 1; row <= rowCount; ++row)
        {
            ws.Cell(row, 1).Value = 2;
            ws.Cell(row, 3).Value = 3;
        }

        Assert.AreEqual(2 * rowCount, ws.Cell("E1").Value);
        Assert.AreEqual(3 * rowCount, ws.Cell("E2").Value);
        Assert.AreEqual(99, ws.Cell("E3").Value);
        Assert.AreEqual(98, ws.Cell("E4").Value);
    }

    [Test]
    public void Many_separate_changes_calculate_dependents()
    {
        const int rowCount = 6000;
        using var wb = Load(ws => ws.Cell("E1").FormulaA1 = $"SUM(A1:A{rowCount})");
        var ws = wb.Worksheet(1);
        for (var row = 1; row <= rowCount; row += 2)
            ws.Cell(row, 1).Value = 1;

        Assert.AreEqual(rowCount / 2, ws.Cell("E1").Value);
    }

    [Test]
    public void Many_changes_of_same_cells_calculate_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("C3").Value = 1;
            ws.Cell("D1").FormulaA1 = "A1+C3";
            ws.Cell("E1").FormulaA1 = "SUM(Second!B1:B3)";
            ws.Workbook.AddWorksheet("Second").Cell("B2").Value = 1;
        });
        var ws = wb.Worksheet(1);
        wb.Worksheet("Second").Cell("B2").Value = 9;

        // The areas are not next to each other, so the engine can't join them.
        for (var i = 1; i <= 3000; ++i)
        {
            ws.Cell("A1").Value = i;
            ws.Cell("C3").Value = i;
        }

        Assert.AreEqual(6000, ws.Cell("D1").Value);
        Assert.AreEqual(9, ws.Cell("E1").Value);
    }

    [Test]
    public void New_array_formula_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("D1").FormulaA1 = "SUM(B1:B3)";
        });
        var ws = wb.Worksheet(1);
        ws.Range("B1:B3").FormulaArrayA1 = "A1*2";
        Assert.AreEqual(6, ws.Cell("D1").Value);
        ws.Range("B1:B3").FormulaArrayA1 = "A1*3";
        Assert.AreEqual(9, ws.Cell("D1").Value);
    }

    [Test]
    public void Change_in_workbook_with_name_that_refers_to_itself_calculates_dependents()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
            ws.Cell("C1").FormulaA1 = "IF(TRUE,1,2)";
        });
        var ws = wb.Worksheet(1);
        wb.DefinedNames.Add("Cycle", "Cycle+1");
        ws.Cell("C1").FormulaA1 = "Cycle";
        ((XLCell)ws.Cell("C1")).Formula!.IsDirty = false;
        ws.Cell("A1").Value = 5;
        Assert.IsTrue(ws.Cell("B1").NeedsRecalculation);
    }

    [Test]
    public void Insert_of_row_forgets_changes()
    {
        using var wb = Load(ws =>
        {
            ws.Cell("A1").Value = 1;
            ws.Cell("B1").FormulaA1 = "A1*10";
        });
        var ws = wb.Worksheet(1);
        ws.Cell("A1").Value = 5;
        Assert.IsTrue(wb.CalcEngine.HasPendingChanges);
        ws.Row(1).InsertRowsAbove(1);

        // All formulas are dirty after an insert.
        Assert.IsFalse(wb.CalcEngine.HasPendingChanges);
        Assert.AreEqual(50, ws.Cell("B2").Value);
    }

    private static XLWorkbook Load(Action<IXLWorksheet> create)
    {
        var stream = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            create(wb.AddWorksheet());
            wb.RecalculateAllFormulas();
            wb.SaveAs(stream, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        return new XLWorkbook(stream);
    }
}

internal static class SavedValueExtensions
{
    /// <summary>
    /// Put a value in the cell of a formula, as the load does. The value shows if the formula was calculated.
    /// </summary>
    internal static void SetSavedValue(this IXLCell cell, XLCellValue value)
    {
        var sheet = (XLWorksheet)cell.Worksheet;
        sheet.Internals.CellsCollection.ValueSlice.SetCellValue(((XLCell)cell).Point, value);
    }
}
