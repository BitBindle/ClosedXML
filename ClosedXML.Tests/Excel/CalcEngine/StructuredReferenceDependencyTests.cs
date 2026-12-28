using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ClosedXML.Excel.CalcEngine;
using ClosedXML.Tests.Utils;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[Issue("174")]
internal class StructuredReferenceDependencyTests
{
    /// <summary>
    /// The table "Data" in C4:E8 has the fields "First", "Second" and "Third" and a totals row. The formulas are in the
    /// other sheet.
    /// </summary>
    private static XLWorkbook CreateWorkbook(out IXLTable table, out IXLWorksheet formulas)
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Table");
        ws.Cell("C4").InsertData(new object[]
        {
            new object[] { "First", "Second", "Third" },
            new object[] { 1, 10, 100 },
            new object[] { 2, 20, 200 },
            new object[] { 3, 30, 300 },
        });
        table = ws.Range("C4:E7").CreateTable("Data");
        table.ShowTotalsRow = true;
        formulas = wb.AddWorksheet("Formulas");
        return wb;
    }

    private static string[] GetAreas(XLWorkbook wb, string formula, string address)
    {
        var cell = (XLCell)wb.Worksheet("Table").Cell(address);
        cell.FormulaA1 = formula;
        var cellFormula = cell.Formula!;
        var dependencies = new DependencyTree().AddFormula(new SheetArea("Table", new Area(cell.Point)), cellFormula, wb);
        return dependencies.Areas.Select(x => x.Name + "!" + x.Area).ToArray();
    }

    [TestCase("Data[]", "C5:E7")]
    [TestCase("Data[#Data]", "C5:E7")]
    [TestCase("Data[#All]", "C4:E8")]
    [TestCase("Data[#Headers]", "C4:E4")]
    [TestCase("Data[#Totals]", "C8:E8")]
    [TestCase("Data[#This Row]", "C6:E6")]
    [TestCase("DATA[second]", "D5:D7")]
    [TestCase("Data[[First]:[Second]]", "C5:D7")]
    [TestCase("Data[[Second]:[First]]", "C5:D7")]
    [TestCase("Data[[#All],[Third]]", "E4:E8")]
    [TestCase("Data[[#Headers],[Second]:[Third]]", "D4:E4")]
    [TestCase("Data[[#Totals],[First]]", "C8")]
    [TestCase("Data[[#This Row],[Second]]", "D6")]
    [TestCase("Data[[#Headers],[#Data],[First]]", "C4:C7")]
    [TestCase("Data[[#Data],[#Totals],[First]]", "C5:C8")]
    public void Dependency_has_same_area_as_calculation(string formula, string expectedArea)
    {
        using var wb = CreateWorkbook(out _, out _);
        CollectionAssert.AreEqual(new[] { "Table!" + expectedArea }, GetAreas(wb, formula, "G6"));

        var expected = Area.Parse(expectedArea);
        var ws = wb.Worksheet("Table");
        ws.Cell("G6").FormulaA1 = $"ROW({formula})&\",\"&COLUMN({formula})&\",\"&ROWS({formula})&\",\"&COLUMNS({formula})";
        Assert.AreEqual($"{expected.TopRow},{expected.LeftColumn},{expected.Height},{expected.Width}", ws.Cell("G6").Value);
    }

    [TestCase("Data[]", "C4:E6")]
    [TestCase("Data[#All]", "C4:E6")]
    [TestCase("Data[Second]", "D4:D6")]
    [TestCase("Data[[#Headers],[#Data],[Second]]", "D4:D6")]
    [TestCase("Data[[#This Row],[Second]]", "D4")]
    public void Table_without_header_row_has_data_in_first_row(string formula, string expectedArea)
    {
        using var wb = CreateWorkbook(out var table, out _);
        table.ShowTotalsRow = false;
        table.ShowHeaderRow = false;
        var ws = wb.Worksheet("Table");
        ws.Row(1).Delete();
        CollectionAssert.AreEqual(new[] { "Table!" + expectedArea }, GetAreas(wb, formula, "G4"));

        var expected = Area.Parse(expectedArea);
        ws.Cell("G4").FormulaA1 = $"ROW({formula})&\",\"&ROWS({formula})";
        Assert.AreEqual($"{expected.TopRow},{expected.Height}", ws.Cell("G4").Value);
    }

    [TestCase("[Second]", "D6", "D5:D7")]
    [TestCase("[[#This Row],[Second]]", "E6", "D6")]
    public void Reference_without_table_name_uses_table_of_cell(string formula, string address, string expectedArea)
    {
        using var wb = CreateWorkbook(out _, out _);
        CollectionAssert.AreEqual(new[] { "Table!" + expectedArea }, GetAreas(wb, formula, address));
    }

    [TestCase("Missing[First]")]
    [TestCase("[First]")]
    [TestCase("Data[[#This Row],[First]]")]
    [TestCase("Data[Missing]")]
    [TestCase("Data[[First]:[Missing]]")]
    public void Reference_without_cells_has_no_area(string formula)
    {
        using var wb = CreateWorkbook(out _, out _);
        CollectionAssert.IsEmpty(GetAreas(wb, formula, "G20"));
    }

    [Test]
    public void Reference_to_part_that_table_does_not_have_is_error()
    {
        using var wb = CreateWorkbook(out var table, out _);
        table.ShowTotalsRow = false;
        table.ShowHeaderRow = false;
        foreach (var part in new[] { "#Headers", "#Totals" })
        {
            CollectionAssert.IsEmpty(GetAreas(wb, $"Data[{part}]", "G6"));
            Assert.AreEqual(XLError.CellReference, wb.Worksheet("Table").Cell("G6").Value);
        }
    }

    [Test]
    public void Sum_range_of_sumif_has_size_of_first_range()
    {
        using var wb = CreateWorkbook(out _, out _);
        CollectionAssert.AreEquivalent(
            new[] { "Table!C5:C7", "Table!E5:E7" },
            GetAreas(wb, "SUMIF(Data[First],\">1\",Data[Third])", "G6"));
    }

    [Test]
    public void Range_operator_joins_table_with_cells_of_the_same_sheet()
    {
        // The two operands can be on the sheet of the table or on the other sheet.
        using var wb = CreateWorkbook(out _, out var formulas);
        var other = wb.AddWorksheet("Other");
        other.Cell("B1").Value = 7;
        formulas.Cell("A1").Value = true;
        formulas.Cell("A2").Value = false;
        var cell = (XLCell)formulas.Cell("G6");
        cell.FormulaA1 = "SUM(IF(A1,Data[Second],Other!B1):IF(A2,Other!C5,Table!C5))";
        var cellFormula = cell.Formula!;
        var dependencies = new DependencyTree().AddFormula(new SheetArea("Formulas", new Area(cell.Point)), cellFormula, wb);
        CollectionAssert.AreEquivalent(
            new[] { "Formulas!A1", "Formulas!A2", "Table!C5:D7", "Other!B1:C5" },
            dependencies.Areas.Select(x => x.Name + "!" + x.Area));

        Assert.AreEqual(66, cell.Value);
        wb.Worksheet("Table").Cell("C6").Value = 12;
        Assert.AreEqual(76, cell.Value);

        formulas.Cell("A1").Value = false;
        Assert.AreEqual(XLError.IncompatibleValue, cell.Value);
        formulas.Cell("A2").Value = true;
        Assert.AreEqual(7, cell.Value);
        other.Cell("C3").Value = 1;
        Assert.AreEqual(8, cell.Value);
    }

    [Test]
    public void Column_name_from_formula_depends_on_header_row_and_all_columns()
    {
        // The table does not read the header row, so the calculation can still change the name of the column.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("Table");
        ws.Cell("A1").Value = "First";
        ws.Cell("B1").FormulaA1 = "D1";
        ws.Cell("A2").Value = 1;
        ws.Cell("B2").Value = 2;
        ws.Cell("D1").Value = "Second";
        wb.RecalculateAllFormulas();
        ws.Range("A1:B2").CreateTable("Data");
        CollectionAssert.AreEqual(new[] { "Table!A2:B2", "Table!A1:B1" }, GetAreas(wb, "Data[Second]", "G6"));

        ws.Cell("G6").FormulaA1 = "SUM(Data[Second])";
        Assert.AreEqual(2, ws.Cell("G6").Value);

        ws.Cell("D1").Value = "Other";
        Assert.True(ws.Cell("G6").NeedsRecalculation);
        Assert.AreEqual(2, ws.Cell("G6").Value);
        Assert.AreEqual("SUM(Data[Other])", ws.Cell("G6").FormulaA1);
    }

    [TestCase("SUM(Data[Second])")]
    [TestCase("SUM(name)")]
    [TestCase("LET(x,Data[Second],SUM(x))")]
    [TestCase("SUM(INDIRECT(\"Data[Second]\"))")]
    public void Changed_cell_recalculates_formula(string formula)
    {
        using var wb = CreateWorkbook(out _, out var formulas);
        wb.DefinedNames.Add("name", "Data[Second]");
        formulas.Cell("A1").FormulaA1 = formula;
        formulas.Cell("A2").FormulaA1 = "A1+1";
        Assert.AreEqual(61, formulas.Cell("A2").Value);

        wb.Worksheet("Table").Cell("D5").Value = 11;

        Assert.True(formulas.Cell("A2").NeedsRecalculation);
        Assert.AreEqual(62, formulas.Cell("A2").Value);
    }

    private static IEnumerable<TestCaseData> TableChanges
    {
        get
        {
            yield return Change("Resize", (_, table) => table.Resize(table.Worksheet.Range("C4:E5")), 10);
            yield return Change("Remove", (_, table) => table.Worksheet.Tables.Remove("Data"), XLError.CellReference);
            yield return Change("Header cell", (_, table) =>
            {
                table.Worksheet.Cell("D4").Value = "Old";
                table.Worksheet.Cell("E4").Value = "Second";
            }, 60, 600);
            yield return Change("Field name", (_, table) =>
            {
                table.Field("Second").Name = "Old";
                table.Field("Third").Name = "Second";
            }, 60, 600);
            yield return Change("Header cells swap names", (_, table) =>
            {
                table.Worksheet.Cell("D4").InsertData(new object[] { new object[] { "Third", "Second" } });
            }, 60, 600);
            yield return Change("Header cell with number", (_, table) => table.Worksheet.Cell("D4").Value = 5, 60, XLError.CellReference);
            yield return Change("Header row again", (_, table) =>
            {
                table.ShowHeaderRow = false;
                table.ShowHeaderRow = true;
                table.Field("Second").Name = "Old";
            }, 60, XLError.CellReference);
            yield return Change("Insert column without header row", (_, table) =>
            {
                table.ShowHeaderRow = false;
                table.Worksheet.Column(4).InsertColumnsBefore(1);
                table.Worksheet.Cell("E5").Value = 11;
            }, 61);
            yield return Change("Delete column without header row", (_, table) =>
            {
                table.ShowHeaderRow = false;
                table.Worksheet.Column(4).Delete();
            }, XLError.CellReference);
            yield return Change("Totals row", (_, table) =>
            {
                table.Worksheet.Cell("D8").Value = 1000;
                table.ShowTotalsRow = false;
            }, 60);
            yield return Change("Header row", (_, table) => table.ShowHeaderRow = false, 60);
            yield return Change("Insert rows", (_, table) =>
            {
                table.Worksheet.Row(6).InsertRowsAbove(1);
                table.Worksheet.Cell("D6").Value = 5;
            }, 65);
            yield return Change("Delete row", (_, table) => table.Worksheet.Row(5).Delete(), 50);
            yield return Change("Insert column", (_, table) =>
            {
                table.Worksheet.Column(4).InsertColumnsBefore(1);
                table.Worksheet.Cell("E5").Value = 11;
            }, 61);
            yield return Change("Delete column", (_, table) => table.Worksheet.Column(4).Delete(), XLError.CellReference);
            yield return Change("Delete field", (_, table) => table.Field("First").Delete(), 60);
            yield return Change("Delete field of reference", (_, table) => table.Field("Second").Delete(), XLError.CellReference);
            yield return Change("Append", (_, table) => table.AppendData(new object[] { new object[] { 4, 40, 400 } }), 100);
            yield return Change("Rename sheet", (_, table) =>
            {
                table.Worksheet.Name = "New name";
                table.Worksheet.Cell("D5").Value = 11;
            }, 61);
            yield return Change("Delete sheet", (wb, _) => wb.Worksheets.Delete("Table"), XLError.CellReference);
            yield return Change("Delete all cells", (_, table) => table.Worksheet.Columns("C:E").Delete(), XLError.CellReference);

            // A new name of a field changes the references of the formulas, but not the text for INDIRECT.
            static TestCaseData Change(string name, Action<XLWorkbook, IXLTable> change, XLCellValue expected, XLCellValue? expectedOfText = null)
                => new TestCaseData(change, expected, expectedOfText ?? expected).SetArgDisplayNames(name);
        }
    }

    [TestCaseSource(nameof(TableChanges))]
    public void Changed_table_recalculates_formula(Action<XLWorkbook, IXLTable> change, XLCellValue expected, XLCellValue expectedOfText)
    {
        using var wb = CreateWorkbook(out var table, out var formulas);
        formulas.Cell("A1").FormulaA1 = "SUM(Data[Second])";
        formulas.Cell("A2").FormulaA1 = "A1";
        formulas.Cell("A3").FormulaA1 = "SUM(INDIRECT(\"Data[Second]\"))";
        Assert.AreEqual(60, formulas.Cell("A2").Value);
        Assert.AreEqual(60, formulas.Cell("A3").Value);

        change(wb, table);

        Assert.AreEqual(expected, formulas.Cell("A2").Value);
        Assert.AreEqual(expectedOfText, formulas.Cell("A3").Value);
    }

    [TestCaseSource(nameof(TableChanges))]
    public void Changed_table_after_load_recalculates_formula_with_loaded_value(Action<XLWorkbook, IXLTable> change, XLCellValue expected, XLCellValue expectedOfText)
    {
        using var ms = new MemoryStream();
        using (var source = CreateWorkbook(out _, out var sourceFormulas))
        {
            sourceFormulas.Cell("A1").FormulaA1 = "SUM(Data[Second])";
            sourceFormulas.Cell("A2").FormulaA1 = "A1";
            sourceFormulas.Cell("A3").FormulaA1 = "SUM(INDIRECT(\"Data[Second]\"))";
            Assert.AreEqual(60, sourceFormulas.Cell("A2").Value);
            source.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        ms.Position = 0;
        using var wb = new XLWorkbook(ms);
        var formulas = wb.Worksheet("Formulas");
        Assert.False(formulas.Cell("A2").NeedsRecalculation);

        change(wb, wb.Worksheet("Table").Table("Data"));

        Assert.True(formulas.Cell("A2").NeedsRecalculation);
        Assert.AreEqual(expected, formulas.Cell("A2").Value);
        Assert.AreEqual(expectedOfText, formulas.Cell("A3").Value);
    }

    [Test]
    public void Copy_to_header_cell_after_load_recalculates_formula_with_loaded_value()
    {
        using var ms = new MemoryStream();
        using (var source = CreateWorkbook(out _, out var sourceFormulas))
        {
            sourceFormulas.Cell("A1").FormulaA1 = "SUM(Data[Second])";
            sourceFormulas.Cell("B1").Value = "Other";
            source.SaveAs(ms, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        ms.Position = 0;
        using var wb = new XLWorkbook(ms);
        var formulas = wb.Worksheet("Formulas");
        Assert.AreEqual(60, formulas.Cell("A1").CachedValue);

        formulas.Cell("B1").CopyTo(wb.Worksheet("Table").Cell("D4"));

        Assert.True(formulas.Cell("A1").NeedsRecalculation);
        Assert.AreEqual("SUM(Data[Other])", formulas.Cell("A1").FormulaA1);
        Assert.AreEqual(60, formulas.Cell("A1").Value);
    }

    [Test]
    public void Resize_to_same_range_recalculates_formula_after_change_of_header_cell()
    {
        using var wb = CreateWorkbook(out var table, out var formulas);
        table.ShowTotalsRow = false;
        formulas.Cell("A1").FormulaA1 = "SUM(Data[Second])";
        Assert.AreEqual(60, formulas.Cell("A1").Value);

        // A direct write does not change the field. The resize reads the header cells again.
        var sheet = (XLWorksheet)wb.Worksheet("Table");
        sheet.Internals.CellsCollection.ValueSlice.SetCellValue(sheet.Cell("D4").Point, "Other");
        Assert.AreEqual(60, formulas.Cell("A1").Value);

        table.Resize(table.AsRange());
        Assert.AreEqual("SUM(Data[Other])", formulas.Cell("A1").FormulaA1);
        Assert.AreEqual(60, formulas.Cell("A1").Value);
    }

    [Test]
    public void Added_table_recalculates_formula_that_uses_its_name()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "Value";
        ws.Cell("A2").Value = 5;
        ws.Cell("C1").FormulaA1 = "SUM(Later[Value])";
        ws.Cell("C2").FormulaA1 = "C1";
        Assert.AreEqual(XLError.CellReference, ws.Cell("C2").Value);

        ws.Range("A1:A2").CreateTable("LATER");
        Assert.AreEqual(5, ws.Cell("C2").Value);

        ws.Cell("A2").Value = 6;
        Assert.AreEqual(6, ws.Cell("C2").Value);
    }

    [Test]
    public void Resized_table_recalculates_formula_without_table_name()
    {
        using var wb = CreateWorkbook(out var table, out _);
        var ws = wb.Worksheet("Table");
        table.ShowTotalsRow = false;
        ws.Cell("E8").FormulaA1 = "SUM([First])";
        Assert.AreEqual(XLError.CellReference, ws.Cell("E8").Value);

        ws.Cell("C8").Value = 4;
        table.Resize(ws.Range("C4:E8"));
        Assert.AreEqual(10, ws.Cell("E8").Value);

        table.Resize(ws.Range("C4:E7"));
        Assert.AreEqual(XLError.CellReference, ws.Cell("E8").Value);
    }

    [Test]
    public void Renamed_sheet_keeps_formula_without_table_name()
    {
        using var wb = CreateWorkbook(out var table, out _);
        var ws = wb.Worksheet("Table");
        table.ShowTotalsRow = false;
        ws.Cell("E7").FormulaA1 = "SUM([First])";
        Assert.AreEqual(6, ws.Cell("E7").Value);

        ws.Name = "Renamed";
        ws.Cell("C8").Value = 4;
        table.Resize(ws.Range("C4:E8"));
        Assert.AreEqual(10, ws.Cell("E7").Value);
    }

    [Test]
    public void Renamed_sheet_in_tree_keeps_formula_without_table_name()
    {
        using var wb = CreateWorkbook(out var table, out _);
        table.ShowTotalsRow = false;
        var ws = (XLWorksheet)wb.Worksheet("Table");
        ws.Cell("E7").FormulaA1 = "SUM([First])";
        var formula = ws.Cell("E7").Formula!;
        var tree = DependencyTree.CreateFrom(wb);

        ws.Name = "Renamed";
        tree.RenameSheet("Table", "Renamed");
        formula.IsDirty = false;
        tree.OnTablesChanged(["Data"], [ws], wb);
        Assert.True(formula.IsDirty);

        formula.IsDirty = false;
        tree.MarkDirty(new SheetArea("Renamed", Area.Parse("C5")));
        Assert.True(formula.IsDirty);
    }

    [Test]
    public void Replaced_formula_does_not_depend_on_table()
    {
        using var wb = CreateWorkbook(out var table, out var formulas);
        table.ShowTotalsRow = false;
        formulas.Cell("A1").FormulaA1 = "SUM(Data[First])";
        formulas.Cell("A2").FormulaA1 = "SUM(Data[First])";
        wb.Worksheet("Table").Cell("E5").FormulaA1 = "SUM([First])";
        wb.Worksheet("Table").Cell("E6").FormulaA1 = "SUM([First])";
        wb.RecalculateAllFormulas();

        formulas.Cell("A1").FormulaA1 = "1+1";
        wb.Worksheet("Table").Cell("E5").FormulaA1 = "1+1";
        wb.RecalculateAllFormulas();
        table.Resize(table.Worksheet.Range("C4:E6"));

        Assert.False(formulas.Cell("A1").NeedsRecalculation);
        Assert.False(wb.Worksheet("Table").Cell("E5").NeedsRecalculation);
        Assert.AreEqual(3, formulas.Cell("A2").Value);
        Assert.AreEqual(3, wb.Worksheet("Table").Cell("E6").Value);
    }

    [Test]
    public void Copied_sheet_has_formula_that_depends_on_copied_table()
    {
        using var wb = CreateWorkbook(out _, out _);
        var ws = wb.Worksheet("Table");
        ws.Cell("E6").FormulaA1 = "SUM([Second])";
        Assert.AreEqual(60, ws.Cell("E6").Value);

        var copy = ws.CopyTo("Copy");
        Assert.AreEqual(60, copy.Cell("E6").Value);

        copy.Cell("D5").Value = 11;
        Assert.AreEqual(61, copy.Cell("E6").Value);
        Assert.AreEqual(60, ws.Cell("E6").Value);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Copied_sheet_uses_new_table_name_in_dependencies(bool showHeaderRow)
    {
        // The name of a table is unique in the workbook. So the table of the copy gets a new name.
        using var wb = CreateWorkbook(out var table, out _);
        table.ShowTotalsRow = false;
        table.ShowHeaderRow = showHeaderRow;
        var ws = wb.Worksheet("Table");
        ws.DefinedNames.Add("name", "Data[Second]");
        ws.Cell("G1").FormulaA1 = "SUM(Data[Second])";
        ws.Range("G2:G3").FormulaArrayA1 = "SUM(Data[Second])";
        ws.Cell("G4").FormulaA1 = "SUM(name)";
        ws.Cell("G5").FormulaA1 = "G1+G3+G4";
        Assert.AreEqual(180, ws.Cell("G5").Value);

        var copy = ws.CopyTo("Copy");
        Assert.AreEqual("SUM(Data1[Second])", copy.Cell("G1").FormulaA1);
        var formula = ((XLCell)copy.Cell("G1")).Formula!;
        var dependencies = new DependencyTree().AddFormula(new SheetArea("Copy", Area.Parse("G1")), formula, wb);
        CollectionAssert.AreEqual(new[] { "Copy!D5:D7" }, dependencies.Areas.Select(x => x.Name + "!" + x.Area));
        wb.RecalculateAllFormulas();
        Assert.AreEqual(180, copy.Cell("G5").Value);

        copy.Cell("D5").Value = 11;
        Assert.False(ws.Cell("G5").NeedsRecalculation);
        Assert.AreEqual(183, copy.Cell("G5").Value);

        copy.Table("Data1").Field("Second").Name = "Old";
        Assert.False(ws.Cell("G5").NeedsRecalculation);
        CollectionAssert.AreEqual(new[] { "SUM(Data1[Old])", "SUM(Data1[Old])", "SUM(name)" }, copy.Range("G2:G4").Cells().Select(cell => cell.FormulaA1));
        Assert.AreEqual("Data1[Old]", copy.DefinedName("name")!.RefersTo);
        copy.Cell("D5").Value = 12;
        Assert.AreEqual(186, copy.Cell("G5").Value);

        table.Name = "Other";
        Assert.False(copy.Cell("G5").NeedsRecalculation);
        Assert.False(ws.Cell("G5").NeedsRecalculation);
        ws.Cell("D5").Value = 11;
        Assert.False(copy.Cell("G5").NeedsRecalculation);
        Assert.AreEqual(183, ws.Cell("G5").Value);
    }

    [Test]
    public void Table_change_marks_only_formulas_that_use_table()
    {
        using var wb = CreateWorkbook(out var table, out var formulas);
        table.ShowTotalsRow = false;
        formulas.Cell("A1").FormulaA1 = "SUM(Data[First])";
        formulas.Cell("A2").FormulaA1 = "SUM(Other[First])";
        formulas.Cell("A3").FormulaA1 = "SUM(Table!C1:E20)";
        wb.RecalculateAllFormulas();

        table.Resize(table.Worksheet.Range("C4:E6"));

        Assert.True(formulas.Cell("A1").NeedsRecalculation);
        Assert.False(formulas.Cell("A2").NeedsRecalculation);
        Assert.False(formulas.Cell("A3").NeedsRecalculation);
    }

    [Test]
    public void Load_with_formula_in_header_cell_does_not_keep_results_of_incomplete_workbook()
    {
        // The load of a table reads the header cells and calculates a formula in them before all tables are loaded.
        using var ms = new MemoryStream();
        using (var source = new XLWorkbook())
        {
            var first = source.AddWorksheet("First");
            first.Cell("A1").Value = "Name";
            first.Cell("A2").Value = 1;
            first.Range("A1:A2").CreateTable("Table_1");
            var second = source.AddWorksheet("Second");
            second.Cell("A1").Value = "Name";
            second.Cell("A2").Value = 2;
            second.Range("A1:A2").CreateTable("Table_2");
            first.Cell("C1").FormulaA1 = "SUM(Table_2[Name])";
            source.SaveAs(ms);
        }

        using var file = AddFormulaToHeaderCell(ms, "\"N\"&amp;\"ame\"");
        using var wb = new XLWorkbook(file);
        Assert.AreEqual("\"N\"&\"ame\"", wb.Worksheet("First").Cell("A1").FormulaA1);
        Assert.AreEqual(2, wb.Worksheet("First").Cell("C1").Value);
    }

    /// <summary>
    /// Replace the text of the cell A1 with a formula without a value. The save writes no formula to a header cell, but a
    /// different program or an older version can write it.
    /// </summary>
    private static MemoryStream AddFormulaToHeaderCell(MemoryStream file, string formula)
    {
        return PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml =>
        {
            var changed = Regex.Replace(xml, "<x:c r=\"A1\"[^>]*>.*?</x:c>", $"<x:c r=\"A1\"><x:f>{formula}</x:f></x:c>");
            Assert.AreNotEqual(xml, changed);
            return changed;
        });
    }

    [Test]
    public void Load_marks_only_formula_without_value_and_its_dependents()
    {
        using var source = new XLWorkbook();
        var ws = source.AddWorksheet();
        ws.Cell("A2").Value = 1;
        ws.Cell("D1").Value = "Name";
        ws.Cell("D2").FormulaA1 = "A2+1";
        ws.Cell("D3").FormulaA1 = "A1&A2";
        ws.Cell("A1").Value = "Name";
        ws.Range("A1:A2").CreateTable("Data");
        var otherSheet = source.AddWorksheet();
        otherSheet.Cell("A1").FormulaA1 = "Sheet1!A2";
        otherSheet.Cell("A2").FormulaA1 = "Sheet1!A1";
        using var saved = new MemoryStream();
        source.SaveAs(saved, new SaveOptions { EvaluateFormulasBeforeSaving = true });

        // Without a value, the load of the table sets the result of the header cell.
        using var file = AddFormulaToHeaderCell(saved, "D1");
        using var wb = new XLWorkbook(file);
        var loaded = wb.Worksheet(1);

        Assert.False(loaded.Cell("D2").NeedsRecalculation);
        Assert.True(loaded.Cell("A1").NeedsRecalculation);
        Assert.True(loaded.Cell("D3").NeedsRecalculation);
        Assert.False(wb.Worksheet(2).Cell("A1").NeedsRecalculation);
        Assert.True(wb.Worksheet(2).Cell("A2").NeedsRecalculation);
        Assert.AreEqual("Name1", loaded.Cell("D3").Value);
        Assert.AreEqual("Name", wb.Worksheet(2).Cell("A2").Value);
    }

    [TestCase("SUMIF")]
    [TestCase("AVERAGEIF")]
    public void Sum_range_of_column_with_formula_in_header_has_size_of_first_range(string function)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "First";
        ws.Cell("D1").Value = "Second";
        ws.Cell("B1").FormulaA1 = "D1";
        ws.Cell("B2").InsertData(new object[] { 2, 2 });
        ws.Cell("E2").InsertData(new object[] { new object[] { 1, 1 }, new object[] { 1, 1 } });
        wb.RecalculateAllFormulas();
        ws.Range("A1:B3").CreateTable("Data");
        ws.Cell("G6").FormulaA1 = $"{function}(E2:F3,\">0\",Data[Second])";
        ws.Cell("C2").Value = 2;
        ws.Cell("C3").Value = 2;
        var oldValue = ws.Cell("G6").Value;

        ws.Cell("C2").Value = 10;

        Assert.True(ws.Cell("G6").NeedsRecalculation);
        Assert.AreNotEqual(oldValue, ws.Cell("G6").Value);
    }

    [Test]
    public void Name_from_formula_in_header_does_not_depend_on_order_of_calculation([Values] bool isTableFirst)
    {
        using var wb = new XLWorkbook();
        var formulas = wb.AddWorksheet("Formulas");
        var ws = wb.AddWorksheet("Table");
        if (isTableFirst)
            ws.Position = 1;

        formulas.Cell("A1").FormulaA1 = "SUM(Data[Second])";
        ws.Cell("A1").Value = "First";
        ws.Cell("B1").FormulaA1 = "D1";
        ws.Cell("D1").Value = "Second";
        ws.Cell("B2").Value = 2;
        wb.RecalculateAllFormulas();
        ws.Range("A1:B2").CreateTable("Data");
        Assert.AreEqual(2, formulas.Cell("A1").Value);

        // The reference stays at its column. A formula with the new name also finds the column.
        formulas.Cell("A2").FormulaA1 = "SUM(Data[Other])";
        ws.Cell("D1").Value = "Other";
        Assert.AreEqual(2, formulas.Cell("A1").Value);
        Assert.AreEqual(2, formulas.Cell("A2").Value);
        Assert.AreEqual("SUM(Data[Other])", formulas.Cell("A1").FormulaA1);
        Assert.False(formulas.Cell("A1").NeedsRecalculation);

        ws.Cell("D1").Value = "Second";
        Assert.AreEqual(2, formulas.Cell("A1").Value);
        Assert.AreEqual(2, formulas.Cell("A2").Value);
    }

    [Test]
    public void Reference_to_row_outside_table_depends_on_name_from_formula()
    {
        // The error of a missing column is different from the error of a row outside the table.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "D1";
        ws.Cell("D1").Value = "First";
        wb.RecalculateAllFormulas();
        ws.Range("A1:A2").CreateTable("Data");
        ws.Cell("F9").FormulaA1 = "Data[[#This Row],[Other]]";
        Assert.AreEqual(XLError.CellReference, ws.Cell("F9").Value);

        ws.Cell("D1").Value = "Other";

        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("F9").Value);
    }

    [Test]
    public void Reference_to_row_outside_table_in_an_intersection_depends_on_name_from_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("G1").Value = "First";
        ws.Cell("A1").FormulaA1 = "G1";
        ws.Cell("A2").Value = 1;
        ws.Range("A1:A2").CreateTable("Data");
        ws.Cell("C9").FormulaA1 = "SUM(Data[[#This Row],[Other]] E1:E9)";
        Assert.AreEqual(XLError.CellReference, ws.Cell("C9").Value);

        ws.Cell("G1").Value = "Other";

        Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("C9").Value);
    }

    [Test]
    public void Missing_name_waits_for_each_header_cell_with_a_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "X9";
        ws.Cell("A2").Value = 1;
        ws.Range("A1:A2").CreateTable("Data");
        ws.Cell("X9").FormulaA1 = "SUM(Data[Missing])";

        // The formula can give the missing name, so the two cells need each other.
        Assert.Throws<InvalidOperationException>(() => wb.RecalculateAllFormulas());
    }

    [TestCase(true)]
    [TestCase(false)]
    public void Header_cell_with_formula_can_use_its_table(bool isCalculatedBefore)
    {
        // The calculation of the header cell reads the names of the columns, and this cell has one of the names.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = "SUM(Data[Second])";
        ws.Cell("B1").Value = "Second";
        ws.Cell("A2").Value = 1;
        ws.Cell("B2").Value = 2;
        ws.Cell("D1").FormulaA1 = "SUM(Data[Second])";
        ws.Cell("E1").FormulaA1 = "A1&D1";
        if (isCalculatedBefore)
            wb.RecalculateAllFormulas();

        ws.Range("A1:B2").CreateTable("Data");

        Assert.AreEqual("22", ws.Cell("E1").Value);
        Assert.True(ws.Cell("A1").HasFormula);
        ws.Cell("B2").Value = 3;
        Assert.AreEqual("33", ws.Cell("E1").Value);

        ws.Cell("A1").Value = "First";
        ws.Cell("D1").FormulaA1 = "SUM(Data[First])";
        Assert.AreEqual("First1", ws.Cell("E1").Value);
    }

    [Test]
    public void Random_changes_of_tables_give_same_results_as_full_calculation([Range(1, 24)] int seed)
    {
        var random = new Random(seed);
        using var wb = CreateWorkbook(out _, out var after);
        var ws = wb.Worksheet("Table");
        var before = wb.AddWorksheet("Before", 1);

        // The calculation starts with the first sheet. So one sheet is before the header cells and one is after them. A
        // formula that reads a header cell moves this cell to the start, so such a formula is at the end.
        string[] parts = ["First", "Second", "", "[First]:[Third]", "[#This Row],[Second]", "#Totals", "[#All],[Third]", "#All", "#Headers"];
        foreach (var formulas in new[] { before, after })
        {
            var row = 1;
            foreach (var name in new[] { "Data", "Other" })
            {
                foreach (var part in parts)
                {
                    formulas.Cell(row, 1).FormulaA1 = $"COUNTA({name}[{part}])";
                    formulas.Cell(row, 2).FormulaA1 = $"SUM({name}[{part}])";
                    formulas.Cell(row++, 3).FormulaA1 = $"A{row - 1}+1";
                }

                formulas.Cell(row, 1).FormulaA1 = $"SUMIF(Table!C5:C9,\">20\",{name}[Second])";
                formulas.Cell(row, 2).FormulaA1 = $"AVERAGEIF(Table!C5:D9,\">20\",{name}[Second])";
                formulas.Cell(row, 3).FormulaA1 = $"SUMIF({name}[First],\">20\",{name}[Third])";
                formulas.Cell(row, 4).FormulaA1 = $"SUMIFS({name}[Third],{name}[First],\">20\")";
                formulas.Cell(row++, 5).FormulaA1 = $"SUBTOTAL(9,{name}[Second])";
            }
        }

        ws.Cell("J1").FormulaA1 = "Before!$H$1";
        ws.Cell("K1").FormulaA1 = "$H$2";
        ws.Cell("L1").FormulaA1 = "Formulas!$H$3&\"\"";
        SetHeaderTexts();
        wb.RecalculateAllFormulas();
        for (var step = 0; step < 40; ++step)
        {
            var table = ws.Tables.FirstOrDefault();
            var change = random.Next(11);
            if (table is null)
            {
                table = ws.Range(4, 3, 6 + random.Next(3), 5).CreateTable(random.Next(2) == 0 ? "Data" : "Other");
            }
            else if (change == 0)
            {
                ws.Tables.Remove(table.Name);
            }
            else if (change == 1)
            {
                RemoveHeaderFormulas(table);
                table.Name = table.Name == "Data" ? "Other" : "Data";
            }
            else if (change == 2)
            {
                RemoveHeaderFormulas(table);
                table.ShowTotalsRow = !table.ShowTotalsRow;
            }
            else if (change == 3)
            {
                RemoveHeaderFormulas(table);

                // A swap of two names changes the columns of the references.
                var (first, second) = (table.Field(0).Name, table.Field(1).Name);
                table.Field(0).Name = "Temporary";
                table.Field(1).Name = first;
                table.Field(0).Name = second;
            }
            else if (change == 4)
            {
                ws.Row(random.Next(5, 8)).InsertRowsAbove(1);
            }
            else if (change == 5)
            {
                RemoveHeaderFormulas(table);
                var address = table.RangeAddress;
                var lastRow = address.FirstAddress.RowNumber + random.Next(2, 6);
                table.Resize(ws.Range(address.FirstAddress.RowNumber, 3, lastRow, 5));
            }
            else if (change is 6 or 7)
            {
                // A copy to the header cells makes the table forget the names of its fields.
                ws.Range("J1:L1").CopyTo(ws.Cell(table.RangeAddress.FirstAddress.RowNumber, 3));
            }
            else if (change == 8)
            {
                SetHeaderTexts();
            }
            else
            {
                ws.Cell(random.Next(5, 9), random.Next(3, 6)).Value = random.Next(100);
            }

            wb.RecalculateDirtyFormulas();
            var results = GetResults();
            wb.RecalculateAllFormulas();
            CollectionAssert.AreEqual(GetResults(), results, $"Step {step}, change {change}.");
        }

        // The next step reads the fields. After that, a table does not see a new result of a header cell.
        void RemoveHeaderFormulas(IXLTable table)
        {
            foreach (var cell in ((XLTable)table).ShownHeadersRow(false).Cells().Where(x => x.HasFormula).Cast<XLCell>())
                cell.SetValue(cell.CachedValue, setTableHeader: false, checkMergedRanges: false);
        }

        void SetHeaderTexts()
        {
            string[] texts = ["First", "Second", "Third"];
            random.Shuffle(texts);
            before.Cell("H1").Value = texts[0];
            ws.Cell("H2").Value = texts[1];
            after.Cell("H3").Value = texts[2];
        }

        string[] GetResults() => wb.Worksheets.SelectMany(x => x.CellsUsed()).Select(x => x.Worksheet.Name + x.Address + "=" + x.CachedValue).ToArray();
    }
}
