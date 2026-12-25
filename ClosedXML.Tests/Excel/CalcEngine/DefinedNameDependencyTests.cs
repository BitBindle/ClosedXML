using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// A formula that uses a defined name needs a new calculation after a change of the name.
/// </summary>
[TestFixture]
[Issue("303")]
internal class DefinedNameDependencyTests
{
    /// <summary>
    /// The cells B1:B9 of "Sheet1" have 1 to 9, and these cells of "Sheet2" have 10 to 90. The workbook has the name "Cost"
    /// for B1 of "Sheet1".
    /// </summary>
    private static XLWorkbook CreateWorkbook()
    {
        var wb = new XLWorkbook();
        var first = wb.AddWorksheet("Sheet1");
        var second = wb.AddWorksheet("Sheet2");
        for (var row = 1; row <= 9; ++row)
        {
            first.Cell(row, 2).Value = row;
            second.Cell(row, 2).Value = 10 * row;
        }

        wb.DefinedNames.Add("Cost", "Sheet1!$B$1");
        return wb;
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb)
    {
        var ms = new MemoryStream();
        wb.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        return new XLWorkbook(ms);
    }

    [Test]
    public void Formula_follows_each_change_of_name()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Sheet1");
        ws.Cell("B1").Value = 7;
        ws.Cell("B2").Value = 9;
        ws.Cell("A1").FormulaA1 = "nm+1";
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("A1").Value);

        // The comparison of names ignores the case.
        var name = ws.DefinedNames.Add("NM", "Sheet1!$B$1");
        Assert.True(ws.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(8, ws.Cell("A1").Value);

        name.RefersTo = "Sheet1!$B$2";
        Assert.True(ws.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(10, ws.Cell("A1").Value);

        // The formula depends on the new cell of the name only.
        ws.Cell("B1").Value = 1;
        Assert.False(ws.Cell("A1").NeedsRecalculation);
        ws.Cell("B2").Value = 20;
        Assert.AreEqual(21, ws.Cell("A1").Value);

        name.Name = "other";
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("A1").Value);
        name.Name = "nm";
        Assert.AreEqual(21, ws.Cell("A1").Value);

        name.Delete();
        Assert.True(ws.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("A1").Value);
    }

    private static IEnumerable<TestCaseData> ChangeCases()
    {
        foreach (var isLoaded in new[] { false, true })
        {
            yield return Case("Refers_to", "Cost", wb => GetCost(wb).RefersTo = "Sheet1!$B$2", 2);
            yield return Case("Set_range", "Cost", wb => GetCost(wb).SetRefersTo(wb.Worksheet(2).Range("B3")), 30);
            yield return Case("Set_ranges", "SUM(Cost)", wb => GetCost(wb).SetRefersTo(new XLRanges(wb) { wb.Worksheet(1).Range("B1:B2"), wb.Worksheet(1).Range("B4") }), 7);
            yield return Case("Add_range_to_name", "SUM(Cost)", wb => wb.Worksheet(1).Range("B2:B3").AddToNamed("Cost"), 6);
            yield return Case("Add_range_to_new_name", "New", wb => wb.Worksheet(1).Range("B2").AddToNamed("New"), 2);
            yield return Case("Constant", "Cost*2", wb => GetCost(wb).RefersTo = "0.25", 0.5);
            yield return Case("Delete", "Cost", wb => GetCost(wb).Delete(), XLError.NameNotRecognized);
            yield return Case("Delete_by_index", "Cost", wb => wb.DefinedNames.Delete(0), XLError.NameNotRecognized);
            yield return Case("Delete_by_name", "Cost", wb => wb.DefinedNames.Delete("COST"), XLError.NameNotRecognized);
            yield return Case("Delete_all", "Cost", wb => wb.DefinedNames.DeleteAll(), XLError.NameNotRecognized);
            yield return Case("Add", "New", wb => wb.DefinedNames.Add("New", "Sheet1!$B$4"), 4);
            yield return Case("Add_range", "New", wb => wb.DefinedNames.Add("New", wb.Worksheet(2).Range("B2")), 20);
            yield return Case("Rename_from_used_name", "Cost", wb => GetCost(wb).Name = "New", XLError.NameNotRecognized);
            yield return Case("Rename_to_used_name", "New", wb => GetCost(wb).Name = "New", 1);
            yield return Case("Sheet_name", "Cost", wb => wb.Worksheet(1).DefinedNames.Add("Cost", "Sheet1!$B$9"), 9);
            yield return Case("Sheet_name_with_prefix", "Sheet2!Cost", wb => wb.Worksheet(2).DefinedNames.Add("Cost", "Sheet2!$B$9"), 90);
            yield return Case("Copy_of_sheet_name", "New", wb => wb.Worksheet(2).DefinedNames.Add("New", "Sheet2!$B$2").CopyTo(wb.Worksheet(1)), 2);
            yield return Case("Lambda", "Twice(B4)", wb => wb.DefinedNames.Add("Twice", "LAMBDA(x,x*2)"), 8);
            yield return Case("Indirect", "SUM(INDIRECT(\"Co\"&\"st\"))", wb => GetCost(wb).RefersTo = "Sheet1!$B$1:$B$3", 6);
            yield return Case("Range_operator", "SUM(Cost:B3)", wb => GetCost(wb).RefersTo = "Sheet1!$B$2", 5);

            TestCaseData Case(string name, string formula, Action<XLWorkbook> change, XLCellValue expected) =>
                new TestCaseData(isLoaded, formula, change, expected).SetArgDisplayNames(isLoaded ? "Load" : "Calculation", name);
        }

        static IXLDefinedName GetCost(XLWorkbook wb) => wb.DefinedName("Cost")!;
    }

    [TestCaseSource(nameof(ChangeCases))]
    public void Change_calculates_formula_and_its_dependents(bool isLoaded, string formula, Action<XLWorkbook> change, XLCellValue expected)
    {
        using var source = CreateWorkbook();
        var sourceSheet = source.Worksheet(1);
        sourceSheet.Cell("A1").FormulaA1 = formula;
        sourceSheet.Cell("A2").FormulaA1 = "IFERROR(\"value \"&A1,\"error\")";
        sourceSheet.Cell("A3").FormulaA1 = "LET(Cost,B5,Cost+1)";
        source.RecalculateAllFormulas();
        using var loaded = SaveAndLoad(source);
        var wb = isLoaded ? loaded : source;
        var ws = wb.Worksheet(1);
        Assert.False(wb.CalcEngine.HasPendingChanges);

        change(wb);

        Assert.True(ws.Cell("A2").NeedsRecalculation);
        Assert.True(ws.Cell("A1").NeedsRecalculation);
        Assert.False(ws.Cell("A3").NeedsRecalculation);
        Assert.AreEqual(expected.IsError ? "error" : "value " + expected, ws.Cell("A2").Value);
        Assert.AreEqual(expected, ws.Cell("A1").Value);
    }

    [Test]
    public void Name_of_sheet_changes_only_formulas_that_look_in_this_sheet()
    {
        using var wb = CreateWorkbook();
        var first = wb.Worksheet(1);
        var second = wb.Worksheet(2);
        first.Cell("A1").FormulaA1 = "Cost";
        first.Cell("A2").FormulaA1 = "Sheet2!Cost";
        second.Cell("A1").FormulaA1 = "Cost";
        second.Cell("A2").FormulaA1 = "Sheet1!Cost+Cost";
        wb.RecalculateAllFormulas();

        second.DefinedNames.Add("Cost", "Sheet2!$B$2");
        Assert.False(first.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(20, first.Cell("A2").Value);
        Assert.AreEqual(20, second.Cell("A1").Value);
        Assert.AreEqual(21, second.Cell("A2").Value);

        // The name of the sheet hides the name of the workbook.
        wb.DefinedName("Cost")!.RefersTo = "Sheet1!$B$3";
        Assert.False(first.Cell("A2").NeedsRecalculation);
        Assert.False(second.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(3, first.Cell("A1").Value);
        Assert.AreEqual(23, second.Cell("A2").Value);

        second.DefinedNames.DeleteAll();
        Assert.False(first.Cell("A1").NeedsRecalculation);
        Assert.AreEqual(3, first.Cell("A2").Value);
        Assert.AreEqual(3, second.Cell("A1").Value);
        Assert.AreEqual(6, second.Cell("A2").Value);
    }

    [Test]
    public void Name_in_name_of_sheet_is_first_a_name_of_that_sheet()
    {
        using var wb = CreateWorkbook();
        var first = wb.Worksheet(1);
        var second = wb.Worksheet(2);
        second.DefinedNames.Add("Total", "Part*2");
        wb.DefinedNames.Add("Part", "1");
        first.Cell("A1").FormulaA1 = "Sheet2!Total";
        Assert.AreEqual(2, first.Cell("A1").Value);

        second.DefinedNames.Add("Part", "Sheet2!$B$1");
        Assert.AreEqual(20, first.Cell("A1").Value);
        second.Cell("B1").Value = 5;
        Assert.AreEqual(10, first.Cell("A1").Value);

        // The formula does not look for the second name in its sheet.
        first.DefinedNames.Add("Part", "100");
        Assert.False(first.Cell("A1").NeedsRecalculation);
        second.DefinedNames.Delete("Part");
        Assert.AreEqual(2, first.Cell("A1").Value);
    }

    [Test]
    public void Change_goes_through_other_names()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        wb.DefinedNames.Add("Outer", "Middle+1");
        wb.DefinedNames.Add("Middle", "Scale(Cost)");
        wb.DefinedNames.Add("Scale", "LAMBDA(x,x*Factor)");
        ws.Cell("A1").FormulaA1 = "Outer";
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("A1").Value);

        wb.DefinedNames.Add("Factor", "Sheet1!$B$5");
        Assert.AreEqual(6, ws.Cell("A1").Value);
        ws.Cell("B5").Value = 50;
        Assert.AreEqual(51, ws.Cell("A1").Value);
        wb.DefinedName("Cost")!.RefersTo = "Sheet1!$B$2";
        Assert.AreEqual(101, ws.Cell("A1").Value);
        wb.DefinedName("Scale")!.RefersTo = "LAMBDA(x,x)";
        Assert.AreEqual(3, ws.Cell("A1").Value);

        // The formula does not use this name now.
        wb.DefinedName("Factor")!.RefersTo = "3";
        Assert.False(ws.Cell("A1").NeedsRecalculation);
    }

    [Test]
    public void Array_formulas_follow_name([Values] bool isLoaded)
    {
        using var source = CreateWorkbook();
        source.DefinedName("Cost")!.RefersTo = "Sheet1!$B$1:$B$2";
        source.Worksheet(1).Range("D1:D3").FormulaArrayA1 = "Cost*2";
        source.Worksheet(1).Cell("F1").SetDynamicFormulaA1("Cost*3");
        source.Worksheet(1).Cell("H1").FormulaA1 = "SUM(D1:D3)+SUM(F1:F5)";
        source.RecalculateAllFormulas();
        using var loaded = SaveAndLoad(source);
        var wb = isLoaded ? loaded : source;
        var ws = wb.Worksheet(1);

        wb.DefinedName("Cost")!.RefersTo = "Sheet1!$B$2:$B$4";

        // A read of a cell without a formula calculates the new spill range.
        Assert.AreEqual(12, ws.Cell("F3").Value);
        Assert.AreEqual("F1:F3", ws.Cell("F1").FormulaReference!.ToString());
        Assert.AreEqual(8, ws.Cell("D3").Value);
        Assert.AreEqual(45, ws.Cell("H1").Value);

        ws.Cell("B4").Value = 0;
        Assert.AreEqual(25, ws.Cell("H1").Value);
        wb.DefinedNames.Delete("Cost");
        Assert.AreEqual(Blank.Value, ws.Cell("F2").Value);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("F1").Value);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("D2").Value);
    }

    [Test]
    public void Change_marks_only_formulas_that_use_name([Values] bool isLoaded)
    {
        using var source = CreateWorkbook();
        source.Worksheet(1).Cell("A1").FormulaA1 = "Cost";
        source.Worksheet(1).Cell("A2").FormulaA1 = "Unknown";
        source.Worksheet(1).Cell("A3").FormulaA1 = "SUM(B1:B9)";
        source.RecalculateAllFormulas();
        using var loaded = SaveAndLoad(source);
        var wb = isLoaded ? loaded : source;

        wb.DefinedNames.Add("Other", "Sheet1!$B$1");
        wb.DefinedName("Cost")!.RefersTo = "Sheet1!$B$1";
        wb.DefinedName("Cost")!.Comment = "Comment";
        wb.DefinedName("Cost")!.Visible = false;

        foreach (var address in new[] { "A1", "A2", "A3" })
            Assert.False(wb.Worksheet(1).Cell(address).NeedsRecalculation);
    }

    [Test]
    public void Print_area_and_print_titles_do_not_change_names()
    {
        using var source = CreateWorkbook();
        source.Worksheet(1).Cell("A1").FormulaA1 = "INDIRECT(\"Cost\")";
        source.Worksheet(1).PageSetup.PrintAreas.Add("A1:B2");
        using var wb = SaveAndLoad(source);
        var ws = wb.Worksheet(1);
        Assert.False(wb.CalcEngine.HasPendingChanges);

        ws.PageSetup.PrintAreas.Clear();
        ws.PageSetup.PrintAreas.Add("A1:B5");
        ws.PageSetup.SetRowsToRepeatAtTop(1, 2);
        ws.PageSetup.SetColumnsToRepeatAtLeft(1, 2);
        Assert.False(wb.CalcEngine.HasPendingChanges);
    }

    [Test]
    public void Failed_change_keeps_name_and_results()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("A1").FormulaA1 = "Cost";
        ws.Cell("A2").FormulaA1 = "Other";
        var name = wb.DefinedName("Cost")!;
        wb.DefinedNames.Add("Other", "2");
        wb.RecalculateAllFormulas();

        Assert.Throws<InvalidOperationException>(() => name.Name = "Other");
        Assert.Throws<ArgumentException>(() => name.Name = "1 2");
        Assert.Throws<ArgumentException>(() => name.RefersTo = "A1");
        Assert.Throws<ArgumentException>(() => name.RefersTo = "");
        Assert.Throws<ArgumentException>(() => wb.DefinedNames.Add("Cost", "5"));

        Assert.False(wb.CalcEngine.HasPendingChanges);
        Assert.AreEqual("Cost", name.Name);
        Assert.AreEqual(1, ws.Cell("A1").Value);
        name.RefersTo = "Sheet1!$B$2";
        Assert.AreEqual(2, ws.Cell("A1").Value);
    }

    [Test]
    public void Exception_of_name_filter_does_not_lose_change()
    {
        var isBroken = false;
        using var wb = new XLWorkbook(new LoadOptions
        {
            CalculationNameFilter = (_, _) => isBroken ? throw new NotSupportedException() : true
        });
        var ws = wb.AddWorksheet();
        var name = wb.DefinedNames.Add("Cost", "1");
        ws.Cell("A1").FormulaA1 = "Cost";
        Assert.AreEqual(1, ws.Cell("A1").Value);

        name.RefersTo = "2";
        isBroken = true;
        Assert.Throws<NotSupportedException>(() => _ = ws.Cell("A1").NeedsRecalculation);
        isBroken = false;
        Assert.AreEqual(2, ws.Cell("A1").Value);
    }

    [Test]
    public void Name_with_formula_that_parser_cannot_read_can_change([Values] bool isLoaded)
    {
        using var source = CreateWorkbook();
        source.Worksheet(1).Cell("A1").FormulaA1 = "Cost+1";
        source.Worksheet(1).Cell("A2").FormulaA1 = "Second+1";
        source.Worksheet(1).Cell("A3").FormulaA1 = "Cost+2";
        source.RecalculateAllFormulas();
        using var loaded = SaveAndLoad(source);
        var wb = isLoaded ? loaded : source;
        var ws = wb.Worksheet(1);

        // The calculation throws for a function with too few arguments.
        wb.DefinedName("Cost")!.RefersTo = "YEAR()";
        Assert.True(ws.Cell("A1").NeedsRecalculation);
        Assert.Throws<ExpressionParseException>(() => _ = ws.Cell("A1").Value);
        var failed = new List<IXLCell>();
        wb.RecalculateDirtyFormulas(failed);
        CollectionAssert.AreEquivalent(new[] { "A1", "A3" }, failed.Select(x => x.Address.ToString()));

        // A new formula with the name is in the dependency tree too.
        ws.Cell("A3").FormulaA1 = "Cost+3";
        wb.DefinedName("Cost")!.RefersTo = "Sheet1!$B$3";
        Assert.AreEqual(4, ws.Cell("A1").Value);
        Assert.AreEqual(6, ws.Cell("A3").Value);
        ws.Cell("B4").Value = 0;
        Assert.False(ws.Cell("A1").NeedsRecalculation);
        ws.Cell("B3").Value = 0;
        Assert.AreEqual(1, ws.Cell("A1").Value);
    }

    /// <summary>
    /// The formulas in A1:A6 use the name "Bad" and have a result of the file. The file has a formula with too few arguments
    /// for the name.
    /// </summary>
    private static XLWorkbook LoadWithUnreadableName()
    {
        using var source = CreateWorkbook();
        source.DefinedNames.Add("Bad", "YEAR(1)");
        source.DefinedNames.Add("Alias", "Bad");
        var ws = source.Worksheet(1);
        ws.Cell("A1").FormulaA1 = "Bad+1";
        ws.Cell("A2").FormulaA1 = "IF(B1=1,Bad,B2)";
        ws.Cell("A3").FormulaA1 = "SUM(Alias)";
        ws.Cell("A4").FormulaA1 = "IFERROR(Bad(B3),1)";
        ws.Cell("A5").FormulaA1 = "IFERROR(Alias(B3),1)";
        ws.Cell("A6").FormulaA1 = "IFERROR(LET(f,Bad,f(B3)),1)";
        ws.Cell("C1").FormulaA1 = "B9*10";
        var ms = new MemoryStream();
        source.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        return new XLWorkbook(PackageEditor.Edit(ms, "xl/workbook.xml", xml => xml.Replace("YEAR(1)", "YEAR()")));
    }

    [Test]
    public void Loaded_formula_with_unreadable_name_keeps_result_after_change_of_other_cell()
    {
        using var wb = LoadWithUnreadableName();
        var ws = wb.Worksheet(1);
        ws.Cell("B9").Value = 50;

        Assert.AreEqual(500, ws.Cell("C1").Value);
        for (var row = 1; row <= 6; ++row)
            Assert.False(ws.Cell(row, 1).NeedsRecalculation, $"A{row}");

        using var saved = SaveAndLoad(wb);
        Assert.AreEqual(1901, saved.Worksheet(1).Cell("A1").CachedValue);
        Assert.AreEqual(1900, saved.Worksheet(1).Cell("A2").CachedValue);
        Assert.AreEqual(500, saved.Worksheet(1).Cell("C1").CachedValue);
    }

    [Test]
    public void Loaded_formula_with_unreadable_name_depends_on_its_cells()
    {
        using var wb = LoadWithUnreadableName();
        var ws = wb.Worksheet(1);
        ws.Cell("B2").Value = 50;
        Assert.True(ws.Cell("A2").NeedsRecalculation);
        Assert.False(ws.Cell("A1").NeedsRecalculation);

        ws.Cell("B3").Value = 50;
        for (var row = 4; row <= 6; ++row)
            Assert.True(ws.Cell(row, 1).NeedsRecalculation, $"A{row}");
    }

    [Test]
    public void Loaded_formula_follows_readable_formula_of_unreadable_name([Values] bool hasTree)
    {
        using var wb = LoadWithUnreadableName();
        var ws = wb.Worksheet(1);
        if (hasTree)
        {
            ws.Cell("B9").Value = 50;
            _ = ws.Cell("C1").Value;
        }

        wb.DefinedName("Bad")!.RefersTo = "Sheet1!$B$4";
        Assert.AreEqual(5, ws.Cell("A1").Value);
        ws.Cell("B4").Value = 40;
        Assert.AreEqual(41, ws.Cell("A1").Value);
        Assert.AreEqual(40, ws.Cell("A2").Value);
        Assert.AreEqual(40, ws.Cell("A3").Value);

        wb.DefinedName("Bad")!.RefersTo = "LAMBDA(x,x*2)";
        Assert.AreEqual(6, ws.Cell("A4").Value);
        Assert.AreEqual(6, ws.Cell("A5").Value);
        Assert.AreEqual(6, ws.Cell("A6").Value);
        ws.Cell("B9").Value = 60;
        for (var row = 1; row <= 6; ++row)
            Assert.False(ws.Cell(row, 1).NeedsRecalculation, $"A{row}");
    }

    [Test]
    public void Names_that_refer_to_each_other_can_change()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        wb.DefinedNames.Add("First", "Second");
        wb.DefinedNames.Add("Second", "First");
        ws.Cell("A1").FormulaA1 = "First(B1)";
        Assert.Throws<InvalidOperationException>(() => _ = ws.Cell("A1").Value);

        wb.DefinedName("Second")!.RefersTo = "LAMBDA(x,x*Sheet1!$B$4)";
        Assert.AreEqual(4, ws.Cell("A1").Value);
        ws.Cell("B9").Value = 0;
        Assert.False(ws.Cell("A1").NeedsRecalculation);
        ws.Cell("B4").Value = 5;
        Assert.AreEqual(5, ws.Cell("A1").Value);
    }

    [Test]
    public void Name_with_too_many_nesting_levels_can_change()
    {
        // Optimized code uses less stack for each level. This number of levels is also too large for it.
        // Linux can give the thread the stack of an earlier thread, which can be four times larger.
        const int count = 5000;
        using var source = CreateWorkbook();
        for (var i = 0; i < count; ++i)
            source.DefinedNames.Add($"Alias_{i}", $"Alias_{i + 1}");

        source.DefinedNames.Add($"Alias_{count}", "7");
        source.Worksheet(1).Cell("A1").FormulaA1 = "Alias_0";
        source.Worksheet(1).Cell("C1").FormulaA1 = "B9*10";
        XLWorkbook wb = null;
        RunWithStack(64 * 1024 * 1024, () => wb = SaveAndLoad(source));
        RunWithStack(256 * 1024, () =>
        {
            // The result of the file does not change after a change of a different cell.
            var ws = wb.Worksheet(1);
            ws.Cell("B9").Value = 50;
            Assert.AreEqual(500, ws.Cell("C1").Value);
            Assert.False(ws.Cell("A1").NeedsRecalculation);

            // A new formula is dirty, and its calculation throws.
            ws.Cell("A2").FormulaA1 = "Alias_0+1";
            Assert.True(ws.Cell("A2").NeedsRecalculation);
            Assert.Throws<ExpressionParseException>(() => _ = ws.Cell("A2").Value);

            wb.DefinedName("Alias_1")!.RefersTo = "Sheet1!$B$4";
            Assert.AreEqual(4, ws.Cell("A1").Value);
            Assert.AreEqual(5, ws.Cell("A2").Value);
            ws.Cell("B4").Value = 40;
            Assert.AreEqual(40, ws.Cell("A1").Value);
            ws.Cell("B9").Value = 60;
            Assert.False(ws.Cell("A2").NeedsRecalculation);
        });
        wb.Dispose();

        static void RunWithStack(int stackSize, Action action)
        {
            Exception exception = null;
            var thread = new Thread(
                () =>
                {
                    try
                    {
                        action();
                    }
                    catch (Exception ex)
                    {
                        exception = ex;
                    }
                },
                stackSize);
            thread.Start();
            thread.Join();
            Assert.IsNull(exception, exception?.ToString());
        }
    }

    [Test]
    public void Change_of_deleted_name_has_no_effect()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(1);
        ws.Cell("A1").FormulaA1 = "Cost";
        ws.Cell("A2").FormulaA1 = "Other";
        var deleted = wb.DefinedName("Cost")!;
        deleted.Delete();
        wb.DefinedNames.Add("Cost", "2");
        wb.RecalculateAllFormulas();

        deleted.Delete();
        deleted.RefersTo = "3";
        deleted.Name = "Other";
        deleted.Delete();

        Assert.False(wb.CalcEngine.HasPendingChanges);
        Assert.AreEqual("Other", deleted.Name);
        Assert.AreEqual("3", deleted.RefersTo);
        Assert.AreEqual("2", wb.DefinedNames.Single().RefersTo);
        Assert.AreEqual(2, ws.Cell("A1").Value);
        Assert.AreEqual(XLError.NameNotRecognized, ws.Cell("A2").Value);
        Assert.Throws<ArgumentException>(() => deleted.Name = "1 2");
    }

    [Test]
    public void Name_with_structured_reference_follows_table()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet(2);
        ws.Cell("B1").Value = "Value";
        var table = ws.Range("B1:B3").CreateTable("Data");
        wb.DefinedNames.Add("Column", "Data[Value]");
        wb.Worksheet(1).Cell("A1").FormulaA1 = "SUM(Column)";
        Assert.AreEqual(50, wb.Worksheet(1).Cell("A1").Value);

        table.Resize(ws.Range("B1:B4"));
        Assert.AreEqual(90, wb.Worksheet(1).Cell("A1").Value);
        ws.Tables.Remove("Data");
        Assert.AreEqual(XLError.CellReference, wb.Worksheet(1).Cell("A1").Value);
    }

    [Test]
    public void Name_that_uses_the_calculation_mode_marks_formula_after_a_change_of_the_mode()
    {
        using var wb = CreateWorkbook();
        var ws = wb.Worksheet("Sheet1");
        var name = wb.DefinedNames.Add("Mode", "INFO(\"recalc\")");
        ws.Cell("A1").FormulaA1 = "Mode";
        Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)"Automatic"));

        wb.CalculateMode = XLCalculateMode.Manual;
        Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)"Manual"));

        // The formula does not use the calculation mode after the change of the name.
        name.RefersTo = "Sheet1!$B$3";
        Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)3));
        wb.CalculateMode = XLCalculateMode.Auto;
        Assert.That(ws.Cell("A1").NeedsRecalculation, Is.False);

        name.RefersTo = "INFO(\"recalc\")";
        Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)"Automatic"));
    }

    [Test]
    public void Changes_of_sheets_keep_correct_results()
    {
        using var wb = CreateWorkbook();
        var first = wb.Worksheet(1);
        var second = wb.Worksheet(2);
        second.DefinedNames.Add("Local", "Sheet2!$B$2");
        first.Cell("A1").FormulaA1 = "Cost";
        first.Cell("A2").FormulaA1 = "Sheet2!Local";
        second.Cell("A1").FormulaA1 = "Local";
        wb.RecalculateAllFormulas();

        first.Row(1).InsertRowsAbove(1);
        second.Row(1).Delete();
        first.Cell("B2").Value = 11;
        second.Cell("B1").Value = 21;
        Assert.AreEqual(11, first.Cell("A2").Value);
        Assert.AreEqual(21, first.Cell("A3").Value);

        // The formula of the copy uses the copy of the name.
        var copy = second.CopyTo("Copy");
        copy.Cell("A1").FormulaA1 = "Local";
        copy.Cell("B1").Value = 31;
        Assert.AreEqual(31, copy.Cell("A1").Value);
        copy.DefinedNames.DeleteAll();
        Assert.False(first.Cell("A3").NeedsRecalculation);
        Assert.AreEqual(XLError.NameNotRecognized, copy.Cell("A1").Value);

        second.Name = "Renamed";
        Assert.AreEqual(21, first.Cell("A3").Value);
        second.DefinedNames.Single().RefersTo = "Renamed!$B$2";
        Assert.AreEqual(30, first.Cell("A3").Value);

        first.Delete();
        copy.Cell("A1").FormulaA1 = "Cost";
        Assert.AreEqual(XLError.CellReference, copy.Cell("A1").Value);
        wb.DefinedName("Cost")!.RefersTo = "Copy!$B$1";
        Assert.AreEqual(31, copy.Cell("A1").Value);
    }

    [Test]
    public void Renamed_sheet_in_tree_keeps_formulas_with_names()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet("Old");
        ws.Cell("A1").FormulaA1 = "Old!Cost+Cost";
        ws.Cell("A2").FormulaA1 = "New!Cost";
        ws.Cell("A3").FormulaA1 = "New!Other";
        ws.Cell("A4").FormulaA1 = "Old!Other";
        var formula = ws.Cell("A1").Formula!;
        var otherFormula = ws.Cell("A2").Formula!;
        var tree = DependencyTree.CreateFrom(wb);
        ws.Name = "New";
        tree.RenameSheet("Old", "New");

        formula.IsDirty = false;
        otherFormula.IsDirty = false;
        tree.MarkNameDependentsDirty([(ws, "cost")], wb);
        Assert.True(formula.IsDirty);
        Assert.True(otherFormula.IsDirty);

        tree.RemoveFormula(formula);
        formula.IsDirty = false;
        otherFormula.IsDirty = false;
        tree.MarkNameDependentsDirty([(ws, "Cost"), (null, "Cost")], wb);
        Assert.False(formula.IsDirty);
        Assert.True(otherFormula.IsDirty);
    }

    [Test]
    public void Random_changes_of_names_give_same_results_as_full_calculation([Range(1, 16)] int seed)
    {
        var random = new Random(seed);
        using var wb = CreateWorkbook();
        var sheets = wb.Worksheets.ToArray();
        string[] names = ["Cost", "Other", "Third"];
        string[] formulas = ["Cost", "SUM(Other)", "SUM(Sheet2!Cost,Third)", "SUM(Sheet1!Other:B3)", "SUM(INDIRECT(\"Third\"))", "IFERROR(Cost(2),Other)", "A1+1", "SUM(A2:A5)"];
        foreach (var sheet in sheets)
        {
            for (var i = 0; i < formulas.Length; ++i)
                sheet.Cell(i + 1, 1).FormulaA1 = formulas[i];

            sheet.Cell("D1").SetDynamicFormulaA1("Other");
            sheet.Cell("F1").FormulaA1 = "SUM(D1:D9)";
        }

        wb.RecalculateAllFormulas();
        for (var step = 0; step < 60; ++step)
        {
            var scope = random.Next(3) is var index && index < 2 ? sheets[index].DefinedNames : wb.DefinedNames;
            var nameIndex = random.Next(3);
            var name = names[nameIndex];
            var change = random.Next(6);
            if (change == 0)
                scope.Delete(name);
            else if (change == 1 && scope.Any() && !scope.Contains(name))
                scope.First().Name = name;
            else if (change == 2)
                sheets[random.Next(2)].Cell(random.Next(1, 7), 2).Value = random.Next(100);
            else if (scope.Contains(name))
                scope.DefinedName(name)!.RefersTo = GetNameFormula(nameIndex);
            else
                scope.Add(name, GetNameFormula(nameIndex));

            if (random.Next(3) == 0)
                continue;

            wb.RecalculateDirtyFormulas(new List<IXLCell>());
            var results = GetResults();
            wb.RecalculateAllFormulas(new List<IXLCell>());
            CollectionAssert.AreEqual(GetResults(), results, $"Step {step}, change {change}.");
        }

        // A name uses only a name that is later in the list. A rename can still make a cycle.
        string GetNameFormula(int nameIndex) => random.Next(7) switch
        {
            6 when nameIndex < 2 => names[nameIndex + 1],
            0 => "5",
            1 => "LAMBDA(x,x*Sheet1!$B$2)",
            2 => $"Sheet2!$B${random.Next(1, 4)}",
            _ => $"Sheet1!$B$1:$B${random.Next(1, 6)}"
        };

        string[] GetResults() => wb.Worksheets.SelectMany(x => x.CellsUsed()).Select(x => x.Worksheet.Name + x.Address + "=" + x.CachedValue).ToArray();
    }
}
