using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests for a new name of a table in the formulas of the workbook.
/// </summary>
[TestFixture]
public class TableRenameTests
{
    [TestCase("SUM(T[A])", "SUM(V.2[A])")]
    [TestCase("SUM( t[ [#Data] , [A]:[B] ] )", "SUM( V.2[ [#Data] , [A]:[B] ] )")]
    [TestCase("SUM(T[])+ROWS(T[#All])", "SUM(V.2[])+ROWS(V.2[#All])")]
    [TestCase("SUM(T[A])&\"T[A]\"", "SUM(V.2[A])&\"T[A]\"")]
    [TestCase("INDIRECT(\"T[A]\")", "INDIRECT(\"T[A]\")")]
    [TestCase("SUM(TT[A])+T(S!T1)", "SUM(TT[A])+T(S!T1)")]
    [TestCase("SUM(T[Missing])", "SUM(V.2[Missing])")]
    [TestCase("[1]!T[A]", "[1]!T[A]", Description = "The table is in a different workbook.")]
    [TestCase("SUM(T[[ z]])+SUM(Other[[ z]])", "SUM(V.2[[ z]])+SUM(Other[[ z]])")]
    [TestCase("SUM(T[A] T[#Data])", "SUM(V.2[A] V.2[#Data])")]
    [TestCase("SUM([1]!T[[ z]] [1]!T[#Data])", "SUM([1]!T[[ z]] [1]!T[#Data])")]
    [Issue("317")]
    public void Only_the_name_of_the_table_changes(string formula, string expected)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.Worksheet.Cell("F1").FormulaA1 = formula;

        table.Name = "V.2";

        Assert.AreEqual(expected, table.Worksheet.Cell("F1").FormulaA1);
    }

    [Test]
    [Issue("317")]
    public void All_formulas_of_the_workbook_use_the_new_name()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFormulaA1 = "SUM(T[A])+SUM([A])";
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        var ws = wb.AddWorksheet("Other");
        ws.Cell("A1").FormulaA1 = "SUM(T[A])";
        ws.Range("B1:B3").FormulaArrayA1 = "T[A]*2";
        ws.Cell("C1").SetDynamicFormulaA1("T[A]");
        ws.Cell("D1").FormulaA1 = "SUM(WorkbookName)+SUM(SheetName)";
        wb.DefinedNames.Add("WorkbookName", "T[A]");
        ws.DefinedNames.Add("SheetName", "T[A]");
        ws.Range("F1:F2").AddConditionalFormat().WhenIsTrue("F1>SUM(T[A])").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("F1:F2").CreateDataValidation().WholeNumber.Between("=MIN(T[A])", "MAX(T[A])");
        var otherTable = ws.Cell("H1").InsertData(new object[] { ("X", "Y"), (1, 2) }).CreateTable("Other");
        otherTable.ShowTotalsRow = true;
        otherTable.Field("X").TotalsRowFormulaA1 = "SUM(T[A])";
        otherTable.ShowTotalsRow = false;

        table.Name = "V";

        Assert.AreEqual("SUM(V[A])+SUM([A])", table.Field("A").TotalsRowFormulaA1);
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("First Name").TotalsRowFunction);
        Assert.AreEqual(("SUBTOTAL(109,V[First Name])", (XLCellValue)60), (table.Worksheet.Cell("B5").FormulaA1, table.Worksheet.Cell("B5").Value));
        CollectionAssert.AreEqual(
            new[] { "SUM(V[A])", "V[A]*2", "V[A]", "SUM(WorkbookName)+SUM(SheetName)" },
            ws.Cells("A1:D1").Select(cell => cell.FormulaA1));
        CollectionAssert.AreEqual(new XLCellValue[] { 6, 2, 1, 12 }, ws.Cells("A1:D1").Select(cell => cell.Value));
        Assert.AreEqual("V[A]", wb.DefinedName("WorkbookName")!.RefersTo);
        Assert.AreEqual("V[A]", ws.DefinedName("SheetName")!.RefersTo);
        Assert.AreEqual("F1>SUM(V[A])", ws.ConditionalFormats.Single().Values.Single().Value.Value);
        Assert.AreEqual(("MIN(V[A])", "MAX(V[A])"), (ws.DataValidations.Single().MinValue, ws.DataValidations.Single().MaxValue));
        otherTable.ShowTotalsRow = true;
        Assert.AreEqual(("SUM(V[A])", (XLCellValue)6), (ws.Cell("H3").FormulaA1, ws.Cell("H3").Value));
    }

    [Test]
    [Issue("317")]
    public void Formula_of_a_column_uses_the_new_name()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = CreateTable(wb).Worksheet;
            ws.Range("B2:B4").FormulaA1 = "SUM(T[A])+SUM(T[Missing])";
            wb.SaveAs(file);
        }

        Assert.AreEqual("SUM(T[A])+SUM(T[Missing])", ReadColumnFormula(file));
        using var loaded = new XLWorkbook(file);

        loaded.Table("T").Name = "V";

        Assert.AreEqual("SUM(V[A])+SUM(V[Missing])", loaded.Worksheet("S").Cell("B3").FormulaA1);
        using var saved = PackageEditor.Save(loaded);
        Assert.AreEqual("SUM(V[A])+SUM(V[Missing])", ReadColumnFormula(saved));

        static string ReadColumnFormula(MemoryStream stream)
        {
            return PackageEditor.Read(stream, "xl/tables/table1.xml").Descendants().Single(x => x.Name.LocalName == "calculatedColumnFormula").Value;
        }
    }

    [Test]
    [Issue("317")]
    public void Sparkline_uses_the_new_name()
    {
        using var file = CreateFileWithSparkline();
        using var loaded = new XLWorkbook(file);

        loaded.Table("T").Name = "V";

        using var saved = PackageEditor.Save(loaded);
        Assert.AreEqual("V[A]", ReadSparklineFormula(saved, "sheet1"));
    }

    [Test]
    [Issue("317")]
    public void Formulas_keep_their_results_after_a_new_name([Values] bool isLoaded, [Values("V", "t")] string newName)
    {
        using var file = new MemoryStream();
        using var source = new XLWorkbook();
        var sourceSheet = CreateTable(source).Worksheet;
        sourceSheet.Cell("F1").FormulaA1 = "SUM(T[A])";
        sourceSheet.Cell("F2").FormulaA1 = "F1*2";
        sourceSheet.Cell("F3").FormulaA1 = "SUM(Name)";
        source.DefinedNames.Add("Name", "T[A]");
        source.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        using var loaded = new XLWorkbook(file);
        var wb = isLoaded ? loaded : source;
        var ws = wb.Worksheet("S");

        wb.Table("T").Name = newName;

        Assert.False(ws.Cells("F1:F3").Any(cell => cell.NeedsRecalculation));
        CollectionAssert.AreEqual(new XLCellValue[] { 6, 12, 6 }, ws.Cells("F1:F3").Select(cell => cell.Value));
        ws.Cell("A2").Value = 11;
        Assert.True(ws.Cells("F1:F3").All(cell => cell.NeedsRecalculation));
        CollectionAssert.AreEqual(new XLCellValue[] { 16, 32, 16 }, ws.Cells("F1:F3").Select(cell => cell.Value));
        wb.Table(newName).Resize("A1:B3");
        CollectionAssert.AreEqual(new XLCellValue[] { 13, 26, 13 }, ws.Cells("F1:F3").Select(cell => cell.Value));
    }

    [Test]
    [Issue("317")]
    public void Text_with_a_name_of_the_table_gets_a_new_result([Values] bool isLoaded)
    {
        using var file = new MemoryStream();
        using var source = new XLWorkbook();
        var sourceSheet = CreateTable(source).Worksheet;
        sourceSheet.Cell("F1").FormulaA1 = "SUM(INDIRECT(\"T[A]\"))";
        sourceSheet.Cell("F2").FormulaA1 = "SUM(INDIRECT(\"V[A]\"))";
        source.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        using var loaded = new XLWorkbook(file);
        var wb = isLoaded ? loaded : source;
        var ws = wb.Worksheet("S");
        CollectionAssert.AreEqual(new XLCellValue[] { 6, XLError.CellReference }, ws.Cells("F1:F2").Select(cell => cell.Value));

        wb.Table("T").Name = "V";

        CollectionAssert.AreEqual(new XLCellValue[] { XLError.CellReference, 6 }, ws.Cells("F1:F2").Select(cell => cell.Value));
    }

    [Test]
    [Issue("317")]
    public void Change_before_the_new_name_reaches_the_formulas([Values] bool isNewNameUsed)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "IFERROR(SUM(V[A]),-1)";
        if (!isNewNameUsed)
            ws.Cell("F2").Clear();

        wb.RecalculateAllFormulas();

        table.Resize("A1:B3");
        table.Name = "V";

        Assert.AreEqual(3, ws.Cell("F1").Value);
        Assert.AreEqual(isNewNameUsed ? 3 : Blank.Value, ws.Cell("F2").Value);
    }

    [Test]
    [Issue("317")]
    public void Formula_with_the_new_name_gets_a_result([Values] bool isLoaded)
    {
        using var file = new MemoryStream();
        using var source = new XLWorkbook();
        var sourceSheet = CreateTable(source).Worksheet;
        sourceSheet.Cell("F1").FormulaA1 = "SUM(T[A])";
        sourceSheet.Cell("F2").FormulaA1 = "SUM(V[A])";
        source.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        using var loaded = new XLWorkbook(file);
        var wb = isLoaded ? loaded : source;
        var ws = wb.Worksheet("S");
        Assert.AreEqual(XLError.CellReference, ws.Cell("F2").CachedValue);

        wb.Table("T").Name = "V";

        CollectionAssert.AreEqual(new XLCellValue[] { 6, 6 }, ws.Cells("F1:F2").Select(cell => cell.Value));
        ws.Cell("A2").Value = 11;
        CollectionAssert.AreEqual(new XLCellValue[] { 16, 16 }, ws.Cells("F1:F2").Select(cell => cell.Value));
    }

    [Test]
    [Issue("317")]
    public void Two_tables_can_exchange_their_names([Values] bool readBetween)
    {
        using var wb = new XLWorkbook();
        var first = CreateTable(wb);
        var second = CreateTable(wb, "S2", "Second");
        second.Worksheet.Cell("A2").Value = 101;
        var ws = wb.AddWorksheet("Other");
        ws.Cell("A1").FormulaA1 = "SUM(T[A])";
        ws.Cell("A2").FormulaA1 = "SUM(Second[A])";
        wb.RecalculateAllFormulas();

        first.Name = "Temporary";
        Read();
        second.Name = "T";
        Read();
        first.Name = "Second";

        Assert.False(ws.Cells("A1:A2").Any(cell => cell.NeedsRecalculation));
        CollectionAssert.AreEqual(new[] { "SUM(Second[A])", "SUM(T[A])" }, ws.Cells("A1:A2").Select(cell => cell.FormulaA1));
        first.Worksheet.Cell("A2").Value = 11;
        CollectionAssert.AreEqual(new XLCellValue[] { 16, 106 }, ws.Cells("A1:A2").Select(cell => cell.Value));

        void Read()
        {
            if (readBetween)
                wb.RecalculateAllFormulas();
        }
    }

    [Test]
    [Issue("317")]
    public void Table_can_get_the_name_of_a_deleted_table()
    {
        using var wb = new XLWorkbook();
        var deleted = CreateTable(wb);
        var table = CreateTable(wb, "S2", "Second");
        var ws = wb.AddWorksheet("Other");
        ws.Cell("A1").FormulaA1 = "SUM(T[A])";
        ws.Cell("A2").FormulaA1 = "SUM(Second[A])";
        deleted.Worksheet.Tables.Remove("T");
        Assert.AreEqual(XLError.CellReference, ws.Cell("A1").Value);

        table.Name = "T";

        CollectionAssert.AreEqual(new[] { "SUM(T[A])", "SUM(T[A])" }, ws.Cells("A1:A2").Select(cell => cell.FormulaA1));
        CollectionAssert.AreEqual(new XLCellValue[] { 6, 6 }, ws.Cells("A1:A2").Select(cell => cell.Value));
    }

    [TestCase("Second")]
    [TestCase("SECOND")]
    [Issue("317")]
    public void Name_of_a_table_of_a_different_sheet_changes_nothing(string name)
    {
        using var wb = new XLWorkbook();
        var first = CreateTable(wb);
        var second = CreateTable(wb, "S2", "Second");
        second.ShowTotalsRow = true;
        second.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        second.Worksheet.Cell("A2").Value = 11;
        var ws = wb.AddWorksheet("Other");
        ws.Cell("A1").FormulaA1 = "SUM(T[A])";
        ws.Cell("A2").FormulaA1 = "SUM(Second[A])";
        wb.RecalculateAllFormulas();

        Assert.Throws<ArgumentException>(() => first.Name = name);
        Assert.Throws<ArgumentException>(() => second.Name = "T");

        Assert.AreEqual(("T", "Second"), (first.Name, second.Name));
        Assert.AreEqual(("SUM(T[A])", "SUM(Second[A])"), (ws.Cell("A1").FormulaA1, ws.Cell("A2").FormulaA1));
        Assert.AreEqual("SUBTOTAL(109,Second[First Name])", second.Worksheet.Cell("B5").FormulaA1);
        Assert.False(ws.Cells("A1:A2").Any(cell => cell.NeedsRecalculation));
        Assert.AreEqual((6, 16), ((double)ws.Cell("A1").Value, (double)ws.Cell("A2").Value));

        // The sheet does not list a removed table, but the user can add it again.
        first.Worksheet.Tables.Remove("T");
        Assert.Throws<ArgumentException>(() => first.Name = name);
        Assert.DoesNotThrow(() => second.Name = "T");
    }

    [Test]
    [Issue("317")]
    public void New_name_of_one_of_two_equal_names_changes_only_its_references([Values] bool isFirstRenamed, [Values] bool readBefore)
    {
        using var file = CreateFileWithEqualNames();
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("Other");
        var firstTotal = wb.Worksheet("S").Cell("B5");
        var secondTotal = wb.Worksheet("S2").Cell("B5");
        if (readBefore)
            wb.RecalculateAllFormulas();

        // The formulas mean the table of the first sheet with the name. A total with a function always belongs to its table.
        var table = wb.Worksheet(isFirstRenamed ? "S" : "S2").Tables.Single();
        table.Name = "V";

        var (firstName, secondName) = isFirstRenamed ? ("V", "T") : ("T", "V");
        Assert.AreEqual(($"SUM({firstName}[A])", $"{firstName}[A]"), (ws.Cell("A1").FormulaA1, wb.DefinedName("Name")!.RefersTo));
        Assert.AreEqual($"SUBTOTAL(109,{firstName}[First Name])", firstTotal.FormulaA1);
        Assert.AreEqual($"SUBTOTAL(109,{secondName}[First Name])", secondTotal.FormulaA1);
        Assert.AreEqual((6, 6), ((double)ws.Cell("A1").Value, (double)ws.Cell("A2").Value));
        Assert.AreEqual((60, 150), ((double)firstTotal.Value, (double)secondTotal.Value));

        table.Name = "W";
        Assert.AreEqual($"SUM({(isFirstRenamed ? "W" : "T")}[A])", ws.Cell("A1").FormulaA1);
        wb.Worksheet("S").Cell("A2").Value = 101;
        wb.Worksheet("S2").Cell("B2").Value = 200;
        Assert.AreEqual((106, 106, 250), ((double)ws.Cell("A1").Value, (double)ws.Cell("A2").Value, (double)secondTotal.Value));
        Assert.True(wb.Worksheets.SelectMany(sheet => sheet.Tables).All(t => t.Field("First Name").TotalsRowFunction == XLTotalsRowFunction.Sum));
    }

    [Test]
    [Issue("317")]
    public void Formula_of_a_column_and_its_cells_stay_equal_when_two_tables_have_equal_names([Values("S", "S2")] string columnSheet, [Values("S", "S2")] string renamedSheet, [Values] bool renamesField)
    {
        const string formula = "T[[#This Row],[A]]*2+SUM(T[A])";
        using var file = CreateFileWithEqualNames(columnSheet, formula);
        using var wb = new XLWorkbook(file);

        // The calculation uses the table of the first sheet with the name, so a new name of the second table does not change it.
        var table = wb.Worksheet(renamedSheet).Tables.Single();
        if (renamesField)
            table.Field("A").Name = "X";
        else
            table.Name = "V";

        var newFormula = (renamedSheet, renamesField) switch
        {
            ("S", true) => "T[[#This Row],[X]]*2+SUM(T[X])",
            ("S", false) => "V[[#This Row],[A]]*2+SUM(V[A])",
            _ => formula,
        };
        using var savedFile = new MemoryStream();
        wb.SaveAs(savedFile);
        using var loaded = new XLWorkbook(savedFile);
        foreach (var workbook in new[] { wb, loaded })
        {
            var field = (XLTableField)workbook.Worksheet(columnSheet).Tables.Single().Field(1);
            CollectionAssert.AreEqual(Enumerable.Repeat(newFormula, 3), field.DataCells.Select(cell => cell.FormulaA1));
            Assert.AreEqual(newFormula, field.GetCalculatedColumnFormula()?.Text);
        }
    }

    private static readonly TestCaseData[] ChangesOfReferences =
    [
        ColumnChange("New field name with only white space", ws => ws.Table("T").Field("A").Name = " ", "SUM(#REF!)+SUM(Other[X])"),
        ColumnChange("New field name with a colon", ws => ws.Table("T").Field("A").Name = "x:y", "SUM(T[[#This Row],[x:y]:[B]])+SUM(Other[X])"),
        ColumnChange("Delete of a column", ws => ws.Table("T").Field("A").Delete(), "SUM(#REF!)+SUM(Other[X])"),
        ColumnChange("Resize without a column", ws => ws.Table("T").Resize("B1:C4"), "SUM(#REF!)+SUM(Other[X])"),
        ColumnChange("Remove of a table", ws => ws.Tables.Remove("Other"), "SUM(T[[#This Row],[A]:[B]])+SUM(Other[X])"),
        ColumnChange("New name of a removed table", ws =>
        {
            var other = ws.Table("Other");
            ws.Tables.Remove("Other");
            other.Name = "New";
            ws.Tables.Add(other);
        }, "SUM(T[[#This Row],[A]:[B]])+SUM(Other[X])"),
    ];

    private static TestCaseData ColumnChange(string name, Action<IXLWorksheet> change, string expected) => new TestCaseData(change, expected).SetArgDisplayNames(name);

    [TestCaseSource(nameof(ChangesOfReferences))]
    [Issue("317")]
    public void Formula_of_a_column_and_its_cells_stay_equal_after_a_change(Action<IXLWorksheet> change, string expected)
    {
        using var file = new MemoryStream();
        using (var source = new XLWorkbook())
        {
            var sheet = source.AddWorksheet("S");
            sheet.Cell("A1").InsertData(new object[] { ("A", "B", "C"), (1, 2, 3), (4, 5, 6), (7, 8, 9) }).CreateTable("T");
            sheet.Cell("H1").InsertData(new object[] { ("X", "Y"), (1, 2) }).CreateTable("Other");
            sheet.Range("C2:C4").FormulaA1 = "SUM(T[[#This Row],[A]:[B]])+SUM(Other[X])";
            source.SaveAs(file);
        }

        using var wb = new XLWorkbook(file);
        change(wb.Worksheet("S"));

        var field = (XLTableField)wb.Table("T").Fields.Last();
        CollectionAssert.AreEqual(Enumerable.Repeat(expected, 3), field.DataCells.Select(cell => cell.FormulaA1));
        Assert.AreEqual(expected, field.GetCalculatedColumnFormula()?.Text);
    }

    private static readonly TestCaseData[] MovesOfColumnFormula =
    [
        ColumnChange("Insert of a row above the first data row", ws => ws.Row(2).InsertRowsAbove(1), FileFormula + "C2"),
        ColumnChange("Insert of a column", ws => ws.Column(1).InsertColumnsBefore(2), FileFormula + "E2"),
        ColumnChange("Insert of a column in the table", ws => ws.Column(2).InsertColumnsBefore(1), FileFormula + "D2"),
        ColumnChange("Resize to a different first row", ws =>
        {
            ws.Cell("A2").Value = " z";
            ws.Table("T").Resize("A2:B4");
        }, FileFormula + "C3"),
        ColumnChange("New formula of the cells", ws => SetFormulas(ws, "D"), Formula + "D2"),
        ColumnChange("New formula of the cells without the first row", ws =>
        {
            SetFormulas(ws, "D");
            ws.Row(2).InsertRowsAbove(1);
        }, Formula + "D2"),
    ];

    // The reference Other[[X]:[X]] keeps its column when Excel fills the cells to the right.
    private const string Formula = "SUM(T[[ z]])+SUM(Other[X] Other[#Data])+SUM(Other[[X]:[X]])+[[ z]]+[1]!T[[ z]]+";

    // The same formula in a file. Each reference has the name of the table.
    private const string FileFormula = "SUM(T[[ z]])+SUM(Other[X] Other[#Data])+SUM(Other[[X]:[X]])+T[[ z]]+[1]!T[[ z]]+";

    private static void SetFormulas(IXLWorksheet ws, string column)
    {
        for (var row = 2; row <= 4; ++row)
            ws.Cell(row, "B").FormulaA1 = $"{Formula}{column}{row}";
    }

    [TestCaseSource(nameof(MovesOfColumnFormula))]
    [Issue("317")]
    public void Move_of_the_formula_of_a_column_keeps_the_text_of_its_structured_references(Action<IXLWorksheet> move, string expected)
    {
        using var file = new MemoryStream();
        using (var source = new XLWorkbook())
        {
            var sheet = source.AddWorksheet("S");
            sheet.Cell("A1").InsertData(new object[] { (" z", "B"), (1, 2), (4, 5), (7, 8) }).CreateTable("T");
            sheet.Cell("H10").InsertData(new object[] { ("X", "Y"), (1, 2) }).CreateTable("Other");
            SetFormulas(sheet, "C");
            source.SaveAs(file);
        }

        using var wb = new XLWorkbook(file);
        move(wb.Worksheet("S"));

        var field = (XLTableField)wb.Table("T").Fields.Last();

        Assert.AreEqual(expected, field.GetCalculatedColumnFormula()?.Text);
    }

    [Test]
    [Issue("317")]
    public void Sort_that_moves_a_column_out_of_a_removed_table_does_not_change_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { ("Z", "B", "C"), (1, 2, 3), (4, 5, 6) });
        var table = ws.Range("A1:B3").CreateTable("T");
        ws.Cell("F1").FormulaA1 = "SUM(T[Z])";
        ws.Tables.Remove("T");

        ws.Range("A1:C3").SortLeftToRight();

        Assert.AreEqual("B,C,Z", string.Join(',', ws.Cells("A1:C1").Select(cell => cell.Value)));
        Assert.AreEqual("SUM(T[Z])", ws.Cell("F1").FormulaA1);
        GC.KeepAlive(table);
    }

    [Test]
    [Issue("317")]
    public void Table_cannot_get_the_name_of_two_equal_names([Values("T", "t")] string name)
    {
        using var file = CreateFileWithEqualNames();
        using var wb = new XLWorkbook(file);
        var third = CreateTable(wb, "S3", "Third");

        Assert.Throws<ArgumentException>(() => third.Name = name);
        Assert.AreEqual("Third", third.Name);
    }

    [Test]
    [Issue("317")]
    public void Object_that_the_sheet_does_not_list_does_not_change_formulas([Values] bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var listed = CreateTable(wb);
        var ws = listed.Worksheet;
        listed.ShowTotalsRow = true;
        listed.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "SUM(Unlisted[X])";
        var table = isRemoved ? listed : ws.Range("H1:I4").AsTable("Unlisted");
        if (isRemoved)
            ws.Tables.Remove("T");

        table.Name = "V";

        Assert.AreEqual("SUM(T[A])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual("SUM(Unlisted[X])", ws.Cell("F2").FormulaA1);
        Assert.AreEqual("SUBTOTAL(109,T[First Name])", ws.Cell("B5").FormulaA1);
    }

    [Test]
    [Issue("317")]
    public void Totals_of_a_removed_table_get_the_new_name_after_an_add()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("A").TotalsRowFormulaA1 = "SUM(T[A])";
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Tables.Remove("T");
        table.Name = "Temporary";
        table.Name = "V";

        ws.Tables.Add(table);

        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("First Name").TotalsRowFunction);
        Assert.AreEqual(("SUBTOTAL(109,V[First Name])", (XLCellValue)60), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
        Assert.AreEqual("SUM(T[A])", ws.Cell("A5").FormulaA1);
    }

    [Test]
    [Issue("317")]
    public void References_without_the_name_of_the_table_stay()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("First Name").Name = " z";
        ws.Cell("B5").FormulaA1 = "SUBTOTAL(109,[[ z]])";
        ws.Cell("A5").FormulaA1 = "SUM([[ z]] [#Data])+ROWS(T[A])";

        table.Name = "Other";

        Assert.AreEqual(("SUBTOTAL(109,[[ z]])", (XLCellValue)60), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
        Assert.AreEqual(("SUM([[ z]] [#Data])+ROWS(Other[A])", (XLCellValue)63), (ws.Cell("A5").FormulaA1, ws.Cell("A5").Value));
    }

    [Test]
    [Issue("317")]
    public void Total_of_a_removed_table_does_not_follow_a_different_table([Values] bool isRenamed)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        var other = CreateTable(wb, "S2", "Other");
        other.Worksheet.Cell("B2").Value = 100;
        ws.Tables.Remove("T");

        other.Name = "T";
        other.Name = "Z";
        if (isRenamed)
            table.Name = "V";
        ws.Tables.Add(table);

        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("First Name").TotalsRowFunction);
        Assert.AreEqual(($"SUBTOTAL(109,{(isRenamed ? "V" : "T")}[First Name])", (XLCellValue)60), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
    }

    [Test]
    [Issue("317")]
    public void Total_of_a_removed_table_follows_a_new_field_name([Values] bool hasOtherTable)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        var other = CreateTable(wb, "S2", "Other");
        other.Worksheet.Cell("B2").Value = 100;
        ws.Tables.Remove("T");
        if (hasOtherTable)
        {
            other.Name = "T";
            other.Name = "Z";
        }

        table.Name = "V";
        table.Field("First Name").Name = "Second Name";
        ws.Tables.Add(table);

        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("Second Name").TotalsRowFunction);
        Assert.AreEqual(("SUBTOTAL(109,V[Second Name])", (XLCellValue)60), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
    }

    [Test]
    [Issue("317")]
    public void Total_of_a_removed_table_with_a_new_name_uses_a_new_result_of_a_header_formula([Values("Last Name", "Q1: Sales", " ")] string result)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Cell("K1").Value = "First Name";
        ws.Cell("B1").FormulaA1 = "K1";
        wb.RecalculateAllFormulas();
        ws.Tables.Remove("T");
        table.Name = "Other";

        ws.Cell("K1").Value = result;
        wb.RecalculateAllFormulas();
        Assert.AreEqual((result, XLTotalsRowFunction.Sum), (table.Field(1).Name, table.Field(1).TotalsRowFunction));
        if (result == "Last Name")
            Assert.AreEqual("SUBTOTAL(109,T[Last Name])", ws.Cell("B5").FormulaA1);

        ws.Cell("K1").Value = "New Name";
        wb.RecalculateAllFormulas();
        ws.Tables.Add(table);

        Assert.AreEqual((XLTotalsRowFunction.Sum, "SUBTOTAL(109,Other[New Name])"), (table.Field(1).TotalsRowFunction, ws.Cell("B5").FormulaA1));
        Assert.AreEqual((XLCellValue)60, ws.Cell("B5").Value);
    }

    [TestCase("A1:B7", 7, 60)]
    [TestCase("A1:B4", 4, 30)]
    [TestCase("B1:B5", 5, 60)]
    [Issue("317")]
    public void Resize_of_a_removed_table_with_a_new_name_keeps_its_totals(string range, int totalsRow, double expected)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Tables.Remove("T");
        table.Name = "Other";
        ws.Cell("A5").FormulaA1 = "MAX(B2:B3)";

        table.Resize(range);

        Assert.AreEqual("SUBTOTAL(109,T[First Name])", ws.Cell(totalsRow, 2).FormulaA1);
        StringAssert.StartsWith("MAX(B2:B", ws.Cell(totalsRow, 1).FormulaA1);
        ws.Tables.Add(table);
        Assert.AreEqual((XLTotalsRowFunction.Sum, "SUBTOTAL(109,Other[First Name])"), (table.Field("First Name").TotalsRowFunction, ws.Cell(totalsRow, 2).FormulaA1));
        Assert.AreEqual((XLCellValue)expected, ws.Cell(totalsRow, 2).Value);
    }

    [Test]
    [Issue("317")]
    public void New_total_of_a_removed_table_uses_its_own_table_after_an_add()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        ws.Tables.Remove("T");
        table.Name = "V";
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;

        // The removed table does not hold its name in the workbook.
        CreateTable(wb, "S2", "V").Name = "Z";
        ws.Tables.Add(table);

        Assert.AreEqual(("SUBTOTAL(109,V[First Name])", (XLCellValue)60), (ws.Cell("B5").FormulaA1, ws.Cell("B5").Value));
    }

    [Test]
    [Issue("317")]
    public void Total_in_the_copy_of_a_removed_table_uses_the_copy([Values] bool hasOtherTable, [Values] bool hasNewName)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Tables.Remove("T");
        if (hasOtherTable)
        {
            var other = CreateTable(wb, "S2", "T");
            other.Worksheet.Cell("B2").Value = 100;
            other.Name = "Z";
        }

        if (hasNewName)
            table.Name = "V";
        var copy = table.CopyTo(wb.AddWorksheet("C"));

        Assert.AreEqual(XLTotalsRowFunction.Sum, copy.Field("First Name").TotalsRowFunction);
        var total = copy.Worksheet.Cell("B5");
        Assert.AreEqual(($"SUBTOTAL(109,{copy.Name}[First Name])", (XLCellValue)60), (total.FormulaA1, total.Value));
    }

    [Test]
    [Issue("317")]
    public void Copy_in_the_area_of_an_unlisted_object_uses_its_own_name_in_the_totals([Values] bool isRemoved, [Values] bool isRenamed)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        var target = wb.AddWorksheet("C");
        var unlisted = target.Range("A1:B5").AsTable("X");
        if (isRemoved)
        {
            unlisted = target.Range("A1:B5").CreateTable("X");
            target.Tables.Remove("X");
            target.Range("A1:B5").Clear();
        }

        if (isRenamed)
            unlisted.Name = "Y";

        var copy = table.CopyTo(target);

        copy.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Average;
        Assert.AreEqual(($"SUBTOTAL(101,{copy.Name}[First Name])", (XLCellValue)20), (target.Cell("B5").FormulaA1, target.Cell("B5").Value));

        copy.Field("First Name").Name = "Second Name";
        Assert.AreEqual(XLTotalsRowFunction.Average, copy.Field("Second Name").TotalsRowFunction);
        Assert.AreEqual(($"SUBTOTAL(101,{copy.Name}[Second Name])", (XLCellValue)20), (target.Cell("B5").FormulaA1, target.Cell("B5").Value));
        GC.KeepAlive(unlisted);
    }

    [TestCase("A1:B5", "A5", XLTotalsRowFunction.Sum)]
    [TestCase("A1:B4", "B5", XLTotalsRowFunction.Custom, Description = "The total stays, but its column moves.")]
    [Issue("317")]
    public void Total_of_a_removed_table_gets_the_new_name_after_a_sort_of_the_columns(string sortedRange, string totalsCell, XLTotalsRowFunction expectedFunction)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Tables.Remove("T");
        table.Name = "V";

        ws.Range(sortedRange).SortLeftToRight(XLSortOrder.Descending);
        ws.Tables.Add(table);

        CollectionAssert.AreEqual(new[] { "First Name", "A" }, table.Fields.Select(field => field.Name));
        var total = ws.Cell(totalsCell);
        Assert.AreEqual(("SUBTOTAL(109,V[First Name])", (XLCellValue)60), (total.FormulaA1, total.Value));
        Assert.AreEqual(expectedFunction, table.Field(total.Address.ColumnNumber - 1).TotalsRowFunction);
    }

    [TestCase("resize")]
    [TestCase("copy")]
    [TestCase("name")]
    [TestCase("hide")]
    [Issue("317")]
    public void Total_of_a_removed_table_stays_at_its_column_when_a_change_follows_a_sort_of_the_columns(string change)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb).SetShowTotalsRow();
        var ws = table.Worksheet;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        ws.Tables.Remove("T");
        table.Name = "V";
        ws.Range("A1:B5").SortLeftToRight(XLSortOrder.Descending);

        IXLTable result = table;
        switch (change)
        {
            case "resize":
                table.Resize("A1:B7");
                break;
            case "copy":
                result = table.CopyTo(wb.AddWorksheet("C"));
                break;
            case "name":
                table.Field(0).Name = "Second Name";
                break;
            default:
                table.SetShowTotalsRow(false).SetShowTotalsRow();
                break;
        }

        if (change != "copy")
            ws.Tables.Add(table);

        var field = result.Field(0);
        Assert.AreEqual((change == "name" ? "Second Name" : "First Name", XLTotalsRowFunction.Sum), (field.Name, field.TotalsRowFunction));
        Assert.AreEqual(($"SUBTOTAL(109,{result.Name}[{field.Name}])", (XLCellValue)60), (field.TotalsCell!.FormulaA1, field.TotalsCell.Value));
        Assert.AreEqual(XLTotalsRowFunction.None, result.Field("A").TotalsRowFunction);
    }

    [TestCase("V")]
    [TestCase("t")]
    [Issue("317")]
    public void Text_of_a_formula_has_the_new_table_name(string name)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        ws.Cell("F2").FormulaA1 = "FORMULATEXT(F1)";
        ws.Cell("F3").FormulaA1 = "F2&\"!\"";
        wb.RecalculateAllFormulas();
        Assert.AreEqual((XLCellValue)"=SUM(T[A])", ws.Cell("F2").Value);

        table.Name = name;

        Assert.False(ws.Cell("F1").NeedsRecalculation);
        Assert.AreEqual(((XLCellValue)$"=SUM({name}[A])", (XLCellValue)$"=SUM({name}[A])!"), (ws.Cell("F2").Value, ws.Cell("F3").Value));
    }

    [Test]
    [Issue("317")]
    public void Reference_stays_at_its_column_when_the_header_cells_swap_their_texts([Values] bool isRemoved)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        var value = ws.Cell("F1").Value;

        // The fields of a table keep their positions. A removed table reads its header cells when the sheet gets it again.
        if (isRemoved)
            ws.Tables.Remove("T");

        ws.Cell("A1").InsertData(new object[] { ("First Name", "A") });
        if (isRemoved)
            ws.Tables.Add(table);

        CollectionAssert.AreEqual(new[] { "First Name", "A" }, table.Fields.Take(2).Select(field => field.Name));
        Assert.AreEqual(("SUM(T[First Name])", value), (ws.Cell("F1").FormulaA1, ws.Cell("F1").Value));
    }

    [TestCase("SUM(T[A])")]
    [TestCase("SUBTOTAL(109,Other[First Name])")]
    [TestCase("SUBTOTAL(109,T[First Name])+1")]
    [Issue("317")]
    public void New_formula_in_the_total_of_a_removed_table_stays(string formula)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        table.ShowTotalsRow = true;
        table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
        CreateTable(wb, "S2", "Other");
        ws.Tables.Remove("T");
        ws.Cell("B5").FormulaA1 = formula;

        table.Name = "V";
        ws.Tables.Add(table);

        Assert.AreEqual(XLTotalsRowFunction.Custom, table.Field("First Name").TotalsRowFunction);
        Assert.AreEqual(formula, ws.Cell("B5").FormulaA1);
    }

    [TestCase(null)]
    [TestCase("")]
    [TestCase("a b")]
    [TestCase("A1")]
    [TestCase("true", Description = "The parser reads the text as a logical value.")]
    [TestCase("Taken")]
    [TestCase("Other")]
    [Issue("317")]
    public void Invalid_name_changes_nothing(string name)
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var ws = table.Worksheet;
        ws.Cell("H1").InsertData(new[] { "X", "Y" }).CreateTable("Other");
        wb.DefinedNames.Add("Taken", "T[A]");
        ws.Cell("F1").FormulaA1 = "SUM(T[A])";
        wb.RecalculateAllFormulas();

        Assert.Throws<ArgumentException>(() => table.Name = name!);

        Assert.AreEqual("T", table.Name);
        Assert.AreSame(table, wb.Table("T"));
        Assert.AreEqual("SUM(T[A])", ws.Cell("F1").FormulaA1);
        Assert.AreEqual("T[A]", wb.DefinedName("Taken")!.RefersTo);
        Assert.False(ws.Cell("F1").NeedsRecalculation);
    }

    [Test]
    [Issue("317")]
    public void Table_with_equal_header_texts_can_get_a_new_name()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell("A1").InsertData(new object[] { ("A", "A"), (1, 10) });
        var table = ws.Range("A1:B2").CreateTable("T");
        ws.Cell("F1").FormulaA1 = "SUM(T[])";

        table.Name = "V";

        Assert.AreSame(table, wb.Table("V"));
        Assert.AreEqual(("SUM(V[])", (XLCellValue)11), (ws.Cell("F1").FormulaA1, ws.Cell("F1").Value));
    }

    [Test]
    [Issue("317")]
    public void Copy_of_a_sheet_uses_its_own_table()
    {
        using var file = CreateFileWithSparkline();
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");
        ws.Cell("G1").FormulaA1 = "SUM(T[A])";
        ws.Range("I1:I2").AddConditionalFormat().WhenIsTrue("I1>SUM(T[A])").Fill.SetBackgroundColor(XLColor.Red);
        ws.Range("I1:I2").CreateDataValidation().WholeNumber.Between("MIN(T[A])", "MAX(T[A])");
        ws.DefinedNames.Add("Name", "T[A]");

        var copy = ws.CopyTo("Copy");

        var copiedName = copy.Tables.Single().Name;
        Assert.AreNotEqual("T", copiedName);
        AssertNames(ws, "T");
        AssertNames(copy, copiedName);
        copy.Tables.Single().Name = "V";
        AssertNames(ws, "T");
        AssertNames(copy, "V");
        using var saved = PackageEditor.Save(wb);
        Assert.AreEqual(("T[A]", "V[A]"), (ReadSparklineFormula(saved, "sheet1"), ReadSparklineFormula(saved, "sheet2")));

        static void AssertNames(IXLWorksheet sheet, string name)
        {
            Assert.AreEqual($"SUM({name}[A])", sheet.Cell("G1").FormulaA1);
            Assert.AreEqual($"I1>SUM({name}[A])", sheet.ConditionalFormats.Single().Values.Single().Value.Value);
            Assert.AreEqual(($"MIN({name}[A])", $"MAX({name}[A])"), (sheet.DataValidations.Single().MinValue, sheet.DataValidations.Single().MaxValue));
            Assert.AreEqual($"{name}[A]", sheet.DefinedName("Name")!.RefersTo);
        }
    }

    [Test]
    [Issue("317")]
    public void Load_of_two_tables_with_the_same_name_does_not_change_a_formula()
    {
        using var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            CreateTable(wb);
            CreateTable(wb, "S2", "Second").Worksheet.Cell("F1").FormulaA1 = "SUM(T[A])";
            wb.SaveAs(file);
        }

        PackageEditor.Edit(file, "xl/tables/table2.xml", xml => xml.Replace("\"Second\"", "\"T\""));
        using var loaded = new XLWorkbook(file);
        loaded.Worksheet("S").Cell("A2").Value = 11;
        Assert.AreEqual(16, loaded.Worksheet("S2").Cell("F1").Value);

        // The save gives the second table a different name, so the formula still means the first table.
        using var saved = PackageEditor.Save(loaded);
        using var reloaded = new XLWorkbook(saved);
        Assert.AreEqual("T", reloaded.Worksheet("S").Tables.Single().Name);
        Assert.AreNotEqual("T", reloaded.Worksheet("S2").Tables.Single().Name);
        Assert.AreEqual(("SUM(T[A])", (XLCellValue)16), (reloaded.Worksheet("S2").Cell("F1").FormulaA1, reloaded.Worksheet("S2").Cell("F1").Value));
    }

    [Test]
    [Issue("317")]
    public void Pivot_table_uses_the_renamed_table_after_a_save_and_a_load()
    {
        using var wb = new XLWorkbook();
        var table = CreateTable(wb);
        var pivotSheet = wb.AddWorksheet("P");
        var pivotTable = pivotSheet.PivotTables.Add("pt", pivotSheet.Cell("A1"), table);
        pivotTable.RowLabels.Add("A");
        pivotTable.Values.Add("First Name");

        table.Name = "V";

        using var file = PackageEditor.Save(wb);
        using (var document = SpreadsheetDocument.Open(file, false))
        {
            var source = document.WorkbookPart!.GetPartsOfType<PivotTableCacheDefinitionPart>().Single().PivotCacheDefinition!.CacheSource!.WorksheetSource!;
            Assert.AreEqual("V", source.Name!.Value);
        }

        using var loaded = new XLWorkbook(file);
        loaded.Worksheet("S").Cell("A1").Value = "Z";
        var cache = loaded.Worksheet("P").PivotTables.Single().PivotCache;
        cache.Refresh();
        CollectionAssert.AreEqual(new[] { "Z", "First Name" }, cache.FieldNames);
        loaded.Table("V").Name = "W";
        Assert.DoesNotThrow(() => cache.Refresh());
    }

    [TestCase("V")]
    [TestCase("t")]
    [Issue("317")]
    public void Calculation_name_filter_gets_the_new_name(string newName)
    {
        using var file = new MemoryStream();
        using (var source = new XLWorkbook())
        {
            CreateTable(source).Worksheet.Cell("F1").FormulaA1 = "SUM(T[A])";
            source.SaveAs(file, new SaveOptions { EvaluateFormulasBeforeSaving = true });
        }

        using var wb = new XLWorkbook(file, new LoadOptions { CalculationNameFilter = (_, name) => name != newName });
        var cell = wb.Worksheet("S").Cell("F1");
        Assert.AreEqual(6, cell.Value);

        wb.Table("T").Name = newName;

        Assert.Throws<InvalidOperationException>(() => _ = cell.Value);
    }

    /// <summary>
    /// Creates a file whose sheets <c>S</c> and <c>S2</c> have a table with the name <c>T</c>. The API does not permit equal names.
    /// </summary>
    /// <param name="columnSheet">The sheet of the table that gets a formula in its second column.</param>
    /// <param name="columnFormula">The formula of the column. It uses the name <c>T</c>.</param>
    private static MemoryStream CreateFileWithEqualNames(string columnSheet = null, string columnFormula = null)
    {
        var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            foreach (var table in new[] { CreateTable(wb), CreateTable(wb, "S2", "Second") })
            {
                table.ShowTotalsRow = true;
                table.Field("First Name").TotalsRowFunction = XLTotalsRowFunction.Sum;
            }

            wb.Worksheet("S2").Cell("B2").Value = 100;
            if (columnSheet is not null)
                wb.Worksheet(columnSheet).Range("B2:B4").FormulaA1 = columnFormula!;

            wb.DefinedNames.Add("Name", "T[A]");
            var ws = wb.AddWorksheet("Other");
            ws.Cell("A1").FormulaA1 = "SUM(T[A])";
            ws.Cell("A2").FormulaA1 = "SUM(Name)";
            wb.SaveAs(file);
        }

        PackageEditor.Edit(file, "xl/tables/table2.xml", xml => xml.Replace("\"Second\"", "\"T\""));
        PackageEditor.Edit(file, "xl/worksheets/sheet2.xml", xml => xml.Replace("Second[", "T["));
        return file;
    }

    private static MemoryStream CreateFileWithSparkline()
    {
        var file = new MemoryStream();
        using var wb = new XLWorkbook();
        CreateTable(wb).Worksheet.SparklineGroups.Add("F1", "A2:A4");
        wb.SaveAs(file);

        // SparklineGroups accepts only a range, but a file can have a different formula.
        PackageEditor.Edit(file, "xl/worksheets/sheet1.xml", xml => xml.Replace("S!A2:A4", "T[A]"));
        return file;
    }

    private static string ReadSparklineFormula(MemoryStream file, string sheetPart)
    {
        return PackageEditor.Read(file, $"xl/worksheets/{sheetPart}.xml").Descendants().Single(x => x.Name.LocalName == "f" && x.Parent!.Name.LocalName == "sparkline").Value;
    }

    private static IXLTable CreateTable(XLWorkbook wb, string sheetName = "S", string tableName = "T")
    {
        var ws = wb.AddWorksheet(sheetName);
        ws.Cell("A1").InsertData(new object[] { ("A", "First Name"), (1, 10), (2, 20), (3, 30) });
        return ws.Range("A1:B4").CreateTable(tableName);
    }
}
