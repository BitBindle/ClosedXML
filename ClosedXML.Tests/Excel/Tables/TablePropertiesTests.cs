using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using ClosedXML.Excel.Exceptions;
using ClosedXML.Tests.Utils;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// The properties of a table that the API does not show must survive a load, a change, a copy and a save.
/// </summary>
[TestFixture]
public class TablePropertiesTests
{
    private const string TableExtension =
        """<ext xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{504A1905-F514-4f6f-8877-14C23A59335A}"><x14:table altText="Title" altTextSummary="Description" /></ext>""";

    [TestCase("T[[#This Row],[a]]*2", "A2*2", null, null)]
    [TestCase("T[[#This Row],[a]]*2", "A2*2", "A3*2", "A4*2")]
    [TestCase("A2*2", null, "T[[#This Row],[a]]*2", null)]
    [TestCase("T[[#This Row],[a]]*2", null, null, null)]
    [Issue("243")]
    public void Save_keeps_the_formula_of_a_column(string columnFormula, string firstFormula, string secondFormula, string thirdFormula)
    {
        using var file = CreateFile(columnFormula, firstFormula, secondFormula, thirdFormula);
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(columnFormula, GetColumnFormula(wb));
    }

    private static readonly TestCaseData[] SheetChanges = new (string Name, string Formula, Action<IXLWorksheet> Change, string Expected)[]
    {
        ("insert of a row above the table", "A2*$E$6", ws => ws.Row(1).InsertRowsAbove(1), "A3*$E$7"),
        ("equal sign before the formula", "=A2*$E$6", ws => ws.Row(1).InsertRowsAbove(1), "A3*$E$7"),
        ("insert of a row above the data", "A2*$E$6", ws => ws.Row(2).InsertRowsAbove(1), "A2*$E$7"),
        ("delete of the first data row", "A2*$E$6", ws => ws.Row(2).Delete(), "A2*$E$5"),
        ("delete of the other data rows", "A2*$E$6", ws => ws.Rows(3, 4).Delete(), "A2*$E$4"),
        ("insert of a column", "A2*$E$6", ws => ws.Column(2).InsertColumnsBefore(1), "A2*$F$6"),
        ("insert of cells in the first data row", "A2*$E$6", ws => ws.Range("B2:B2").InsertColumnsBefore(1), "A2*$E$6"),
        ("change of another sheet", "A2*Other!$G$2", ws => ws.Workbook.Worksheet("Other").Row(1).InsertRowsAbove(1), "A2*Other!$G$3"),
        ("new name of a sheet", "A2*Other!$G$2", ws => ws.Workbook.Worksheet("Other").Name = "New name", "A2*'New name'!$G$2"),
        ("new name of a column", "T[[#This Row],[a]]*2", ws => ws.Table("T").Field("a").Name = "x[1]", "T[[#This Row],[x'[1']]]*2"),
        ("new header cells", "T[[#This Row],[a]]-T[[#This Row],[b]]", ws => ws.Cell("A1").InsertData(new[] { ("b", "a") }), "T[[#This Row],[b]]-T[[#This Row],[a]]"),
        ("new name of the table", "SUM(T[a],T[[#This Row],[b]],T[#Totals])", ws => ws.Table("T").Name = "New", "SUM(New[a],New[[#This Row],[b]],New[#Totals])"),
        ("new column of another table", "SUM(Other[x])", ws => ws.Workbook.Table("Other").Field(0).Name = "y", "SUM(Other[y])"),
        ("delete of a column", "T[[#This Row],[a]]*2", ws => ws.Table("T").Field("a").Delete(), "#REF!*2"),
        ("delete of one of two columns", "SUM(T[[#This Row],[a]:[b]])", ws => ws.Table("T").Field("a").Delete(), "SUM(T[[#This Row],[b]])"),
        ("delete of another table", "SUM(Other[x])", ws => ws.Workbook.Worksheet("Other").Tables.Remove("Other"), "SUM(#REF!)"),
        ("delete of the sheet of another table", "SUM(Other[x])", ws => ws.Workbook.Worksheet("Other").Delete(), "SUM(#REF!)"),
        ("delete of another sheet", "A2*Other!$G$2", ws => ws.Workbook.Worksheet("Other").Delete(), "A2*#REF!"),
        ("unknown table", "SUM(Unknown[x],T[unknown])", ws => ws.Table("T").Field("a").Name = "x", "SUM(Unknown[x],T[unknown])"),
        ("sort of the columns", "A2*2", ws => ws.Range("B1:C4").SortLeftToRight(XLSortOrder.Descending), "#REF!*2"),
        ("sort and insert of columns", "B2*2", ws => { ws.Range("B1:C4").SortLeftToRight(XLSortOrder.Descending); ws.Column(2).InsertColumnsBefore(1); }, "A2*2"),
        ("insert, sort and insert of columns", "B2*2", ws => { ws.Column(1).InsertColumnsBefore(1); ws.Range("C1:D4").SortLeftToRight(XLSortOrder.Descending); ws.Column(3).InsertColumnsBefore(1); }, "B2*2"),
        ("sort of the columns to the right", "T[[#This Row],[a]]+D2", ws => { ws.Range("B1:C4").SortLeftToRight(XLSortOrder.Descending); ws.Range("A1:B4").SortLeftToRight(XLSortOrder.Descending); ws.Column(2).InsertColumnsBefore(1); }, "T[[#This Row],[a]]+C2"),
        ("not valid formula", "A2*", ws => ws.Row(1).InsertRowsAbove(1), "A2*"),
    }.Select(change => new TestCaseData(change.Formula, change.Change, change.Expected).SetArgDisplayNames(change.Name)).ToArray();

    [TestCaseSource(nameof(SheetChanges))]
    [Issue("243")]
    public void Formula_of_a_column_changes_with_the_workbook(string formula, Action<IXLWorksheet> change, string expected)
    {
        using var file = CreateFile(formula);
        using var wb = new XLWorkbook(file);

        change(wb.Worksheet("S"));

        Assert.AreEqual(expected, GetColumnFormula(wb));
    }

    private static readonly TestCaseData[] ChangesOfAnotherSheet = new (string Name, Action<IXLWorksheet> Change, string ExpectedCell)[]
    {
        ("delete", other => other.Delete(), "A2*#REF!"),
        ("new name", other => other.Name = "New", "A2*New!$G$2"),
    }.Select(change => new TestCaseData(change.Change, change.ExpectedCell).SetArgDisplayNames(change.Name)).ToArray();

    [TestCaseSource(nameof(ChangesOfAnotherSheet))]
    [Issue("243")]
    public void Change_of_a_sheet_in_the_formulas_of_the_cells_keeps_the_formula_of_the_column(Action<IXLWorksheet> change, string expectedCell)
    {
        // The formula of the column does not have the sheet, but the formulas of the cells have it.
        using var file = CreateFile("T[[#This Row],[a]]*2", "A2*Other!$G$2", "A3*Other!$G$2", "A4*Other!$G$2");
        using var wb = new XLWorkbook(file);

        change(wb.Worksheet("Other"));

        Assert.AreEqual(expectedCell, wb.Worksheet("S").Cell("C2").FormulaA1);
        Assert.AreEqual("T[[#This Row],[a]]*2", GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void Formula_of_a_moved_column_is_the_formula_of_its_cells()
    {
        using var file = CreateFile("A2*$E$6", "A2*$E$6", "A3*$E$6", null);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");

        ws.Range("B1:C4").SortLeftToRight(XLSortOrder.Descending);

        Assert.AreEqual("c", ws.Cell("B1").GetText());
        Assert.AreEqual(ws.Cell("B2").FormulaA1, GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void New_formula_of_all_cells_replaces_the_formula_of_the_column()
    {
        using var file = CreateFile("T[[#This Row],[a]]*2", "A2*2", "A3*2", "A4*2");
        using var wb = new XLWorkbook(file);
        var column = wb.Table("T").Field("c").DataCells;

        foreach (var cell in column)
            cell.FormulaR1C1 = "RC1*3";

        Assert.AreEqual("$A2*3", GetColumnFormula(wb));

        foreach (var cell in column)
            cell.Value = 5;

        Assert.IsNull(GetColumnFormula(wb));
    }

    [TestCase("A2*2", "A3*3", "A4*3")]
    [TestCase("A2*2", null, "A4*2")]
    [TestCase("A2*2", null, null)]
    [Issue("243")]
    public void New_formula_of_all_cells_replaces_the_formula_when_the_loaded_cells_are_different(string firstFormula, string secondFormula, string thirdFormula)
    {
        using var file = CreateFile("T[[#This Row],[a]]*3", firstFormula, secondFormula, thirdFormula);
        using var wb = new XLWorkbook(file);
        Assert.AreEqual("T[[#This Row],[a]]*3", GetColumnFormula(wb));

        foreach (var cell in wb.Table("T").Field("c").DataCells)
            cell.FormulaA1 = $"A{cell.Address.RowNumber}*2";

        Assert.AreEqual("A2*2", GetColumnFormula(wb));
    }

    [TestCase("A2*2", "A3*3", "A4*3", 2)]
    [TestCase("A2*2", "A3*3", "A4*3", 3)]
    [TestCase("A2*2", null, null, 2)]
    [TestCase("E3*2", "A3*3", "E3*2", 3)]
    [Issue("243")]
    public void Delete_of_rows_does_not_change_the_formula_of_the_column(string firstFormula, string secondFormula, string thirdFormula, int deletedRow)
    {
        using var file = CreateFile("T[[#This Row],[a]]*4", firstFormula, secondFormula, thirdFormula);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");

        ws.Row(deletedRow).Delete();
        ws.Row(3).Delete();

        Assert.AreEqual("T[[#This Row],[a]]*4", GetColumnFormula(wb));

        ws.Row(2).InsertRowsAbove(1);
        ws.Row(3).Delete();

        Assert.AreEqual("T[[#This Row],[a]]*4", GetColumnFormula(wb));
    }

    [TestCase("A2*2", 3, false)]
    [TestCase("A2*2", 1, false)]
    [TestCase("A2*$E$8", 3, false)]
    [TestCase("A2*2", 3, true)]
    [TestCase("A2*E2", 3, true)]
    [TestCase("A2*E2", 1, true)]
    [Issue("243")]
    public void New_rows_after_a_delete_of_all_data_rows_have_the_formula_of_the_column(string formula, int rowsInOneDelete, bool hasTotalsRow)
    {
        using var file = CreateFile(formula, "A2*2", "A3*2", "A4*2");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");
        const int firstRow = 2;
        const int lastRow = 4;
        ws.Tables.Remove("U");
        ws.Table("T").ShowTotalsRow = hasTotalsRow;
        for (var row = lastRow; row >= firstRow; row -= rowsInOneDelete)
        {
            if (hasTotalsRow)
                ws.Range(row - rowsInOneDelete + 1, 1, row, 3).Delete(XLShiftDeletedCells.ShiftCellsUp);
            else
                ws.Rows(row - rowsInOneDelete + 1, row).Delete();
        }

        ws.Table("T").Resize(hasTotalsRow ? "A1:C5" : "A1:C4");

        Assert.AreEqual(formula.Replace("$E$8", "$E$5"), GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void Delete_of_the_header_row_does_not_change_the_formula_of_the_column()
    {
        using var file = CreateFile("A2*4", "A2*2", "A3*3", "A4*3");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");
        ws.Cell("C2").Value = "c";
        ws.Cell("A2").Value = "x";
        ws.Cell("B2").Value = "y";
        ws.Cell("C3").FormulaA1 = "A3*2";

        ws.Row(1).Delete();

        Assert.AreEqual("A2*4", GetColumnFormula(wb));
    }

    [TestCase("A2+$A$1&\"A2\"&A1", "A3+$A$1&\"A2\"&A2", "A4+$A$1&\"A2\"&A3", true)]
    [TestCase("LOG10(A2)+Sheet2!B2+2", "LOG10(A3)+Sheet2!B3+2", "LOG10(A4)+Sheet2!B4+2", true)]
    [TestCase("A2*2", "a3*2", "A4*2", true)]
    [TestCase("A1048576", "A1", "A2", true)]
    [TestCase("A2*2", "A3*3", "A4*4", false)]
    [TestCase("A2*2", "A2*2", "A2*2", false)]
    [TestCase("SUM(A2:A9)", "SUM(A3:A10)", "SUM(A4:A11)", true)]
    [TestCase("SUM(A2:A9)", "SUM(A3:A10)", "SUM(A4:A11,1)", false)]
    [Issue("243")]
    public void Formula_that_the_file_has_in_all_cells_is_not_a_new_formula(string firstFormula, string secondFormula, string thirdFormula, bool isSame)
    {
        using var file = CreateFile("T[[#This Row],[a]]*4", firstFormula, secondFormula, thirdFormula);
        using var wb = new XLWorkbook(file);

        // The formula is new only if the loaded cells are different.
        var dataCells = wb.Table("T").Field("c").DataCells.ToList();
        var formula = dataCells[0].FormulaR1C1;
        foreach (var cell in dataCells)
            cell.FormulaR1C1 = formula;

        Assert.AreEqual(isSame ? "T[[#This Row],[a]]*4" : firstFormula, GetColumnFormula(wb));
    }

    private static readonly TestCaseData[] RemovedCells = new (string Name, Action<IXLWorksheet> Change)[]
    {
        ("resize", ws => ws.Table("T").Resize("A1:C3")),
        ("resize with a totals row", ws => { ws.Table("T").ShowTotalsRow = true; ws.Table("T").Resize("A1:C4"); }),
        ("delete with a shift to the left", ws => ws.Range("C4").Delete(XLShiftDeletedCells.ShiftCellsLeft)),
        ("delete with a shift up", ws => ws.Range("C4").Delete(XLShiftDeletedCells.ShiftCellsUp)),
        ("insert with a shift to the right", ws => ws.Range("C4").InsertColumnsBefore(1)),
        ("insert with a shift down", ws => ws.Range("C3").InsertRowsAbove(1)),
    }.SelectMany(change => new[] { null, "A2*2" }, (change, formula) =>
        new TestCaseData(formula, change.Change).SetArgDisplayNames(change.Name, formula ?? "no formula")).ToArray();

    [TestCaseSource(nameof(RemovedCells))]
    [Issue("243")]
    public void Change_that_moves_cells_out_of_the_table_does_not_change_the_formula_of_the_column(string formula, Action<IXLWorksheet> change)
    {
        using var file = CreateFile("T[[#This Row],[a]]*4", formula, formula?.Replace("A2", "A3"), "A4*3");
        using var wb = new XLWorkbook(file);

        change(wb.Worksheet("S"));

        Assert.AreEqual("T[[#This Row],[a]]*4", GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void New_cells_after_a_resize_do_not_change_the_formula_of_the_column()
    {
        using var file = CreateFile("T[[#This Row],[a]]*2", "A2*2", "A3*2", "A4*2");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");

        ws.Table("T").Resize("A1:C5");
        ws.Cell("C5").FormulaA1 = "A5*2";

        Assert.AreEqual("T[[#This Row],[a]]*2", GetColumnFormula(wb));
    }

    [TestCase("insert")]
    [TestCase("delete")]
    [Issue("243")]
    public void Formula_keeps_its_row_after_a_resize_and_a_shift_in_the_columns_of_the_table(string change)
    {
        using var file = CreateFile("T[[#This Row],[a]]*E2");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");

        ws.Row(2).InsertRowsAbove(2);
        ws.Table("T").Resize("A1:C3");
        if (change == "insert")
            ws.Range("A3:C3").InsertRowsAbove(1);
        else
            ws.Range("A3:C3").Delete(XLShiftDeletedCells.ShiftCellsUp);

        Assert.AreEqual("T[[#This Row],[a]]*E2", GetColumnFormula(wb));
    }

    [TestCase("insert", "A2*$F$6")]
    [TestCase("delete", "A2*$E$6")]
    [Issue("243")]
    public void Formula_stays_in_its_column_after_a_shift_of_all_data_cells(string change, string expected)
    {
        using var file = CreateFile(change == "insert" ? "A2*$E$6" : "A2*$F$6");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");

        if (change == "insert")
            ws.Range("C2:C6").InsertColumnsBefore(1);
        else
            ws.Range("C2:C6").Delete(XLShiftDeletedCells.ShiftCellsLeft);

        Assert.AreEqual(expected, GetColumnFormula(wb));
    }

    [TestCase("insert", "$A2*3")]
    [TestCase("delete", "$A2*3")]
    [TestCase("append", "$A2*3")]
    [TestCase("resize", "$A2*3")]
    [TestCase("save", "$A2*3")]
    [TestCase("insert after a removal of the formulas", null)]
    [Issue("243")]
    public void New_formula_of_the_column_stays_after_a_change_of_the_rows(string change, string expected)
    {
        using var file = CreateFile("T[[#This Row],[a]]*2", "A2*2", "A3*2", "A4*2");
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");
        var table = wb.Table("T");
        foreach (var cell in table.Field("c").DataCells)
        {
            if (expected is null)
                cell.Value = 5;
            else
                cell.FormulaR1C1 = "RC1*3";
        }

        if (change.StartsWith("insert"))
            ws.Row(3).InsertRowsAbove(1);
        else if (change == "delete")
            ws.Row(3).Delete();
        else if (change == "append")
            table.AppendData(new[] { (1, 2) });
        else if (change == "resize")
            table.Resize("A1:C6");
        else
            wb.SaveAs(new MemoryStream());

        ws.Cell("C2").FormulaA1 = "1+1";

        Assert.AreEqual(expected, GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void New_rows_do_not_change_the_formula_of_the_column()
    {
        using var file = CreateFile("T[[#This Row],[a]]*2", "A2*2", "A3*2", "A4*2");
        using var wb = new XLWorkbook(file);

        wb.Table("T").AppendData(new[] { (1, 2), (3, 4) });

        Assert.AreEqual("T[[#This Row],[a]]*2", GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void Copy_of_a_sheet_has_the_formula_of_the_column_with_the_names_of_the_copies()
    {
        using var file = CreateFile("SUM(T[a],U[z],Other[x],S!$A$1)");
        using var wb = new XLWorkbook(file);

        wb.Worksheet("S").CopyTo("Copy");

        Assert.AreEqual("SUM(T_1[a],U_1[z],Other[x],S!$A$1)", GetColumnFormula(wb, "T_1"));
        Assert.AreEqual("SUM(T[a],U[z],Other[x],S!$A$1)", GetColumnFormula(wb));
    }

    [Test]
    [Issue("243")]
    public void Copy_of_a_table_to_another_workbook_keeps_the_names_of_the_other_tables()
    {
        using var file = CreateFile("SUM(T[a],Other[x])");
        using var wb = new XLWorkbook(file);
        using var otherWorkbook = new XLWorkbook();

        wb.Table("T").CopyTo(otherWorkbook.AddWorksheet());

        Assert.AreEqual("SUM(T[a],Other[x])", GetColumnFormula(otherWorkbook));
    }

    [TestCase("copy of the sheet")]
    [TestCase("copy of the table")]
    [TestCase("copy to another workbook")]
    [Issue("243")]
    public void Copy_does_not_have_the_deleted_columns_of_a_formula(string change)
    {
        using var file = CreateFile("T[[#This Row],[a]]*2+SUM(T[[a]:[b]],T[#Data])");
        using var wb = new XLWorkbook(file);
        wb.Table("T").Field("a").Delete();
        using var otherWorkbook = new XLWorkbook();
        var target = change == "copy to another workbook" ? otherWorkbook : wb;
        var copy = change switch
        {
            "copy of the sheet" => wb.Worksheet("S").CopyTo("Copy").Tables.First(),
            "copy of the table" => wb.Table("T").CopyTo(wb.AddWorksheet("Copy")),
            _ => wb.Table("T").CopyTo(otherWorkbook.AddWorksheet())
        };
        copy.Name = "New";

        Assert.AreEqual("#REF!*2+SUM(New[b],New[#Data])", GetColumnFormula(target, "New"));
    }

    [Test]
    [Issue("243")]
    public void Save_keeps_the_connection_of_a_table_with_its_query()
    {
        using var file = CreateFile(null, change: AddQueryTable);
        using var wb = new XLWorkbook(file);

        ReadTable(wb, "T", part =>
        {
            var table = part.Table!;
            Assert.AreEqual(TableValues.QueryTable, table.TableType!.Value);
            Assert.AreEqual(new[] { ("1", 1u), ("2", 2u), ("3", 3u) }, table.TableColumns!.Elements<TableColumn>().Select(c => (c.UniqueName!.Value, c.QueryTableFieldId!.Value)));
            Assert.AreEqual(3, part.QueryTableParts.Single().QueryTable!.Descendants<QueryTableField>().Count());
        });
    }

    [Test]
    [Issue("243")]
    public void Query_table_does_not_have_a_deleted_column_or_a_new_column()
    {
        using var file = CreateFile(null, change: AddQueryTable);
        using var wb = new XLWorkbook(file);

        wb.Table("T").Field("a").Delete();
        wb.Table("T").InsertColumnsAfter(1);

        ReadTable(wb, "T", part =>
        {
            Assert.AreEqual(new uint?[] { 2, 3, null }, part.Table!.TableColumns!.Elements<TableColumn>().Select(c => c.QueryTableFieldId?.Value));
            var refresh = part.QueryTableParts.Single().QueryTable!.QueryTableRefresh!;
            Assert.AreEqual(new[] { "b", "c" }, refresh.QueryTableFields!.Elements<QueryTableField>().Select(f => f.Name!.Value));
            Assert.AreEqual(2, refresh.QueryTableFields.Count!.Value);
            Assert.AreEqual(new[] { "a" }, refresh.QueryTableDeletedFields!.Elements<DeletedField>().Select(f => f.Name!.Value));
        });
    }

    [Test]
    [Issue("243")]
    public void Copy_of_a_query_table_is_a_usual_table()
    {
        using var file = CreateFile(null, change: AddQueryTable);
        using var wb = new XLWorkbook(file);

        wb.Worksheet("S").CopyTo("Copy");

        ReadTable(wb, "T_1", part =>
        {
            Assert.IsNull(part.Table!.TableType);
            Assert.IsEmpty(part.QueryTableParts);
            Assert.IsTrue(part.Table.TableColumns!.Elements<TableColumn>().All(c => c.QueryTableFieldId is null && c.UniqueName is null));
        });
    }

    [Test]
    [Issue("243")]
    public void Save_keeps_the_cell_styles_that_the_workbook_has()
    {
        using var file = CreateFile(null, change: part =>
        {
            var table = part.Table!;
            table.HeaderRowCellStyle = "Normal";
            table.DataCellStyle = "Normal";
            table.TotalsRowCellStyle = "Unknown";
            var column = table.TableColumns!.Elements<TableColumn>().First();
            column.HeaderRowCellStyle = "Unknown";
            column.DataCellStyle = "Normal";
            column.TotalsRowCellStyle = "Normal";
        });
        using var wb = new XLWorkbook(file);
        wb.Worksheet("S").CopyTo("Copy");

        foreach (var name in new[] { "T", "T_1" })
        {
            ReadTable(wb, name, part =>
            {
                var table = part.Table!;
                Assert.AreEqual(("Normal", "Normal", (string)null), (table.HeaderRowCellStyle?.Value, table.DataCellStyle?.Value, table.TotalsRowCellStyle?.Value));
                var column = table.TableColumns!.Elements<TableColumn>().First();
                Assert.AreEqual(((string)null, "Normal", "Normal"), (column.HeaderRowCellStyle?.Value, column.DataCellStyle?.Value, column.TotalsRowCellStyle?.Value));
            });
        }
    }

    [TestCase("load")]
    [TestCase("copy of the sheet")]
    [TestCase("copy of the table")]
    [TestCase("copy to another workbook")]
    [TestCase("template")]
    [Issue("243")]
    public void Table_keeps_the_comment_and_the_alternative_text_and_the_formats(string change)
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(folder.FullName, "file.xlsx");
            using (var file = CreateFile(null, change: AddComment))
                File.WriteAllBytes(path, file.ToArray());

            using var wb = change == "template" ? XLWorkbook.OpenFromTemplate(path) : new XLWorkbook(path);
            using var otherWorkbook = new XLWorkbook();
            var target = change == "copy to another workbook" ? otherWorkbook : wb;
            var copy = change switch
            {
                "copy of the sheet" => wb.Worksheet("S").CopyTo("Copy").Tables.First(),
                "copy of the table" => wb.Table("T").CopyTo(wb.AddWorksheet("Copy")),
                "copy to another workbook" => wb.Table("T").CopyTo(otherWorkbook.AddWorksheet()),
                _ => wb.Table("T")
            };

            ReadTable(target, copy.Name, part =>
            {
                Assert.AreEqual("Comment", part.Table!.Comment!.Value);
                Assert.AreEqual("Title", part.Table.Descendants<X14.Table>().Single().AltText!.Value);
                var formats = ((SpreadsheetDocument)part.OpenXmlPackage).WorkbookPart!.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!;
                Assert.AreEqual(21, formats.ElementAt((int)part.Table.DataFormatId!.Value).Descendants<FontSize>().Single().Val!.Value);
            });
        }
        finally
        {
            folder.Delete(true);
        }
    }

    [TestCase("table")]
    [TestCase("column")]
    [TestCase("sheet of the table")]
    [Issue("243")]
    public void Save_deletes_the_slicer_of_a_deleted_column(string deleted)
    {
        using var file = CreateFile(null, change: part => AddSlicers(part));
        using var wb = new XLWorkbook(file);

        if (deleted == "table")
            wb.Worksheet("S").Tables.Remove("T");
        else if (deleted == "column")
            wb.Table("T").Field("a").Delete();
        else
            wb.Worksheet("S").Delete();

        // The slicer of the other table stays.
        AssertSlicers(wb, ["x"]);
        Assert.IsFalse(wb.DefinedNames.Contains("Slicer_a"));

        wb.Worksheet("Other").Tables.Remove("Other");

        AssertSlicers(wb, []);
    }

    [Test]
    [Issue("243")]
    public void Save_keeps_the_slicers_of_the_columns()
    {
        using var file = CreateFile(null, change: part => AddSlicers(part));
        using var wb = new XLWorkbook(file);

        wb.Table("T").Field("a").Name = "new";
        wb.Table("T").Field("b").Delete();

        AssertSlicers(wb, ["a", "x"]);
    }

    [Test]
    [Issue("243")]
    public void Failed_save_to_another_file_keeps_the_defined_name_of_a_slicer()
    {
        using var file = CreateFile(null, change: part => AddSlicers(part));
        using var wb = new XLWorkbook(file);
        wb.Table("T").Field("a").Delete();

        using var readOnlyStream = new MemoryStream(new byte[10], writable: false);
        Assert.Catch(() => wb.SaveAs(readOnlyStream));

        Assert.IsTrue(wb.DefinedNames.Contains("Slicer_x"));
        AssertSlicers(wb, ["x"]);
    }

    private static readonly TestCaseData[] SlicerShapes = new (string Name, string Shapes, string[] Expected)[]
    {
        ("Group with another slicer", Group("G", Frame(2, "a") + Frame(3, "x")), ["G", "x"]),
        ("Group with a picture", Group("G", Picture(3, "p") + Frame(2, "a")), ["G", "p"]),
        ("Group with only the slicer", Group("G", Frame(2, "a")), []),
        ("Nested group with a shape", Group("G", Group("H", Frame(2, "a") + Shape(3, "s"))), ["G", "H", "s"]),
        ("Nested group with only the slicer", Group("G", Group("H", Frame(2, "a")) + Shape(3, "s")), ["G", "s"]),
        ("Nested groups without another shape", Group("G", Group("H", Frame(2, "a"))), []),
        ("Alternate content", Alternate(Frame(2, "a"), Shape(0, "")), []),
        ("Alternate content in a group", Group("G", Alternate(Frame(2, "a"), Shape(0, "")) + Alternate(Frame(3, "x"), Shape(0, ""))), ["G", "x", ""]),
        ("Group in alternate content", Alternate(Group("G", Frame(2, "a") + Frame(3, "x")), Group("G", Shape(2, "a") + Shape(3, "x"))), ["G", "x", "G", "x"]),
        ("Group with only the slicer in alternate content", Alternate(Group("G", Frame(2, "a")), Group("G", Shape(2, "a"))), [])
    }.Select(data => new TestCaseData(data.Shapes, data.Expected).SetArgDisplayNames(data.Name)).ToArray();

    [TestCaseSource(nameof(SlicerShapes))]
    [Issue("243")]
    public void Save_deletes_only_the_shape_of_the_deleted_slicer(string shapes, string[] expectedShapes)
    {
        using var file = CreateFile(null, change: part => AddSlicers(part, drawing: Anchor(shapes) + Anchor(Shape(9, "Last"))));
        using var wb = new XLWorkbook(file);

        wb.Table("T").Field("a").Delete();

        AssertSlicers(wb, ["x"], shapes: [.. expectedShapes, "Last"]);
    }

    [Test]
    [Issue("243")]
    public void Save_deletes_all_slicers_of_a_deleted_column([Values] bool isOnePart)
    {
        using var file = CreateFile(null, change: part => AddSlicers(part, slicers: [("a", "a"), ("x", "x"), ("a2", "a"), ("x2", "x")], isOnePart: isOnePart));
        using var wb = new XLWorkbook(file);
        AssertSlicers(wb, ["a", "a2", "x", "x2"], caches: ["a", "x"]);

        wb.Table("T").Field("a").Delete();

        AssertSlicers(wb, ["x", "x2"], caches: ["x"]);
    }

    [Test]
    [Issue("243")]
    public void Save_keeps_the_slicer_of_a_pivot_table([Values] bool isOnePart)
    {
        using var file = CreateFile(null, change: part => AddSlicers(part, slicers: [("a", "a"), ("x", "x"), ("pivot", "pivot")], isOnePart: isOnePart));
        using var wb = new XLWorkbook(file);

        wb.Worksheet("S").Tables.Remove("T");
        wb.Worksheet("Other").Tables.Remove("Other");

        AssertSlicers(wb, ["pivot"]);
    }

    /// <summary>
    /// A failed save in place changes the source of the workbook, so the next save starts from the changed source.
    /// </summary>
    [Test]
    [Issue("243")]
    public void Save_after_a_failed_save_in_place_deletes_the_slicer(
        [Values("file", "stream")] string source,
        [Values("earlier sheet", "sheet of the slicer", "later sheet", "validation")] string failure)
    {
        using var stream = CreateFile(null, change: part =>
        {
            AddQueryTable(part);
            AddSlicers(part, slicers: [("a", "a"), ("x", "x"), ("a2", "a")]);
        });
        using var file = new TemporaryFile();
        if (source == "file")
            File.WriteAllBytes(file.Path, stream.ToArray());

        using (var wb = source == "file" ? new XLWorkbook(file.Path) : new XLWorkbook(stream))
        {
            wb.Table("T").Field("a").Delete();
            if (failure == "validation")
            {
                Assert.Throws<ApplicationException>(() => wb.Save(validate: true));
            }
            else if (failure == "sheet of the slicer")
            {
                using var image = TestHelper.GetStreamFromResource(TestHelper.GetResourcePath(@"Images\SampleImagePng.png"));
                var pictures = wb.Worksheet("Other").Pictures;
                pictures.Add(image, "Broken").ImageStream.Dispose();
                Assert.Throws<ObjectDisposedException>(() => wb.Save(validate: false));
                pictures.Delete("Broken");
            }
            else
            {
                var failingSheet = wb.AddWorksheet("Failing", failure == "earlier sheet" ? 1 : 3);
                failingSheet.Cell("A1").InsertData(new[] { "a", "1" });
                failingSheet.Range("A1:A2").CreateTable();
                failingSheet.Row(2).Delete();
                Assert.Throws<EmptyTableException>(() => wb.Save(validate: false));
                failingSheet.Delete();
            }

            wb.Save(validate: false);
        }

        using var saved = source == "file" ? new MemoryStream(File.ReadAllBytes(file.Path)) : stream;
        AssertSavedSlicers(saved, ["x"]);
        using var document = SpreadsheetDocument.Open(saved, false);
        var refresh = GetTablePart(document, "T").QueryTableParts.Single().QueryTable!.QueryTableRefresh!;
        Assert.AreEqual(new[] { "b", "c" }, refresh.QueryTableFields!.Elements<QueryTableField>().Select(f => f.Name!.Value));
        Assert.AreEqual(new[] { "a" }, refresh.QueryTableDeletedFields!.Elements<DeletedField>().Select(f => f.Name!.Value));
    }

    [TestCase("cell", "Column1", "b", "c")]
    [TestCase("range", "Column1", "Column2", "c")]
    [TestCase("row", "Column1", "Column2", "Column3")]
    [TestCase("cells", "Column1", "b", "Column3")]
    [TestCase("formats of the cells", "a", "b", "c")]
    [TestCase("sheet", "Column1", "Column2", "Column3")]
    [TestCase("formats", "a", "b", "c")]
    [TestCase("sort", "x1", "y1", "z1")]
    [TestCase("merge", "a", "Column2", "c")]
    [Issue("243")]
    public void Change_of_the_header_cells_changes_the_fields(string change, params string[] expectedNames)
    {
        using var file = CreateFile(null);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");
        var table = ws.Table("T");
        Assert.AreEqual("a", table.Field(0).Name);

        switch (change)
        {
            case "cell":
                ws.Cell("A1").Clear();
                break;
            case "range":
                ws.Range("A1:B2").Clear(XLClearOptions.Contents);
                break;
            case "row":
                ws.Row(1).Clear();
                break;
            case "cells":
                ws.Cells("A1:A2,C1,J9").Clear();
                break;
            case "formats of the cells":
                ws.Cells("A1:C1").Clear(XLClearOptions.AllFormats);
                break;
            case "sheet":
                ws.Clear(XLClearOptions.Contents);
                break;
            case "merge":
                ws.Range("A1:B1").Merge();
                break;
            case "formats":
                ws.Range("A1:C1").Clear(XLClearOptions.AllFormats);
                break;
            default:
                ws.Cell("A2").InsertData(new[] { ("x1", "y1", "z1") });
                ws.Range("A1:C2").Sort(1, XLSortOrder.Descending);
                break;
        }

        ReadTable(wb, "T", part => Assert.AreEqual(expectedNames, part.Table!.TableColumns!.Elements<TableColumn>().Select(c => c.Name!.Value)));
        Assert.AreEqual(expectedNames, table.Fields.Select(f => f.Name));
        Assert.AreEqual(expectedNames, ws.Range("A1:C1").Cells().Select(c => c.GetText()));
    }

    [TestCase("A1:C2", "x1")]
    [TestCase("B1:C2", "a")]
    [Issue("243")]
    public void Sort_throws_when_the_new_header_row_has_equal_names(string range, string secondValue)
    {
        using var file = CreateFile(null);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S");
        ws.Cell("A2").InsertData(new[] { ("x1", secondValue, "z1") });

        Assert.Throws<ArgumentException>(() => ws.Range(range).Sort("2", XLSortOrder.Descending));

        Assert.AreEqual(new[] { "a", "b", "c", "x1", secondValue, "z1" }, ws.Range("A1:C2").Cells().Select(c => c.GetText()));
        ReadTable(wb, "T", part => Assert.AreEqual(new[] { "a", "b", "c" }, part.Table!.TableColumns!.Elements<TableColumn>().Select(c => c.Name!.Value)));
    }

    [Test]
    [Issue("243")]
    public void Copy_over_a_table_keeps_the_function_of_a_total()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { new object[] { "a", "b" }, new object[] { 1, 2 } });
        var table = ws.Range("A1:B2").CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;

        ws.Range("A1:B3").CopyTo(ws.Range("E1:F3"));
        ws.Range("E1:F3").CopyTo(ws.Range("A1:B3"));

        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("b").TotalsRowFunction);
        Assert.AreEqual(new[] { "a", "b" }, table.Fields.Select(f => f.Name));
    }

    /// <summary>
    /// Creates a file with the sheets <c>S</c> and <c>Other</c>. The sheet <c>S</c> has the table <c>T</c> in A1:C4 and the
    /// table <c>U</c> in H1:H3. The sheet <c>Other</c> has the table <c>Other</c> in A1:A2.
    /// </summary>
    private static MemoryStream CreateFile(string columnFormula, string firstFormula = null, string secondFormula = null, string thirdFormula = null, Action<TableDefinitionPart> change = null)
    {
        var file = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet("S");
            ws.Cell("A1").InsertData(new object[] { new object[] { "a", "b", "c" }, new object[] { 1, 2, 3 }, new object[] { 4, 5, 6 }, new object[] { 7, 8, 9 } });
            ws.Range("A1:C4").CreateTable("T");
            var formulas = new[] { firstFormula, secondFormula, thirdFormula };
            for (var i = 0; i < formulas.Length; ++i)
            {
                if (formulas[i] is { } formula)
                    ws.Cell(i + 2, 3).FormulaA1 = formula;
            }

            ws.Cell("H1").InsertData(new object[] { "z", 1, 2 });
            ws.Range("H1:H3").CreateTable("U");

            var other = wb.AddWorksheet("Other");
            other.Cell("A1").InsertData(new object[] { "x", 1 });
            other.Range("A1:A2").CreateTable("Other");
            wb.SaveAs(file);
        }

        using (var document = SpreadsheetDocument.Open(file, true))
        {
            var part = GetTablePart(document, "T");
            var lastColumn = part.Table!.TableColumns!.Elements<TableColumn>().Last();
            lastColumn.CalculatedColumnFormula = columnFormula is null ? null : new CalculatedColumnFormula(columnFormula);
            change?.Invoke(part);
        }

        return file;
    }

    private static void AddQueryTable(TableDefinitionPart part)
    {
        var columns = part.Table!.TableColumns!.Elements<TableColumn>().ToList();
        part.Table.TableType = TableValues.QueryTable;
        var fields = new QueryTableFields { Count = 3 };
        foreach (var column in columns)
        {
            column.UniqueName = column.Id!.Value.ToString();
            column.QueryTableFieldId = column.Id;
            fields.AppendChild(new QueryTableField { Id = column.Id, Name = column.Name, TableColumnId = column.Id });
        }

        part.AddNewPart<QueryTablePart>().QueryTable = new QueryTable(new QueryTableRefresh(fields) { NextId = 4 }) { Name = "Query", ConnectionId = 1 };
    }

    private static void AddComment(TableDefinitionPart part)
    {
        var stylesheet = ((SpreadsheetDocument)part.OpenXmlPackage).WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
        stylesheet.DifferentialFormats = new DifferentialFormats(new DifferentialFormat(new Font(new FontSize { Val = 21 })));
        part.Table!.Comment = "Comment";
        part.Table.DataFormatId = 0;
        part.Table.AppendChild(new TableExtensionList { InnerXml = TableExtension });
    }

    /// <summary>
    /// Adds slicers to the sheet <c>Other</c>. The default is a slicer of the column <c>a</c> and a slicer of the table <c>Other</c>.
    /// </summary>
    /// <param name="part">The part of the table <c>T</c>.</param>
    /// <param name="slicers">
    /// The names of the slicers and the names of their caches. The cache <c>a</c> is for the column <c>a</c>, the cache
    /// <c>x</c> is for the table <c>Other</c>. The other caches are for a pivot table.
    /// </param>
    /// <param name="isOnePart">Are all slicers in one part?</param>
    /// <param name="drawing">The anchors of the drawing. The default is one anchor for each slicer.</param>
    private static void AddSlicers(TableDefinitionPart part, (string Name, string Cache)[] slicers = null, bool isOnePart = false, string drawing = null)
    {
        slicers ??= [("a", "a"), ("x", "x")];
        var workbookPart = ((SpreadsheetDocument)part.OpenXmlPackage).WorkbookPart!;
        var otherTable = GetTablePart((SpreadsheetDocument)part.OpenXmlPackage, "Other");
        var worksheetPart = workbookPart.WorksheetParts.Single(sheet => sheet.TableDefinitionParts.Contains(otherTable));
        var workbook = workbookPart.Workbook!;
        workbook.DefinedNames ??= new DefinedNames();

        var cacheReferences = new X15.SlicerCaches();
        foreach (var name in slicers.Select(slicer => slicer.Cache).Distinct())
        {
            var cachePart = workbookPart.AddNewPart<SlicerCachePart>();
            cachePart.SlicerCacheDefinition = new X14.SlicerCacheDefinition { Name = $"Slicer_{name}", SourceName = name };
            if (name is "a" or "x")
            {
                var table = name == "a" ? part.Table! : otherTable.Table!;
                var tableCache = new X15.TableSlicerCache { TableId = table.Id, Column = table.TableColumns!.Elements<TableColumn>().First().Id };
                cachePart.SlicerCacheDefinition.AppendChild(
                    new X14.SlicerCacheDefinitionExtensionList(new SlicerCacheDefinitionExtension(tableCache) { Uri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" }));
            }

            cacheReferences.AppendChild(new X14.SlicerCache { Id = workbookPart.GetIdOfPart(cachePart) });
            workbook.DefinedNames.AppendChild(new DefinedName("#N/A") { Name = $"Slicer_{name}" });
        }

        workbook.AppendChild(new WorkbookExtensionList(new WorkbookExtension(cacheReferences) { Uri = "{46BE6895-7355-4a93-B00E-2C351335B9C9}" }));

        var slicerReferences = new X14.SlicerList();
        SlicersPart slicersPart = null;
        foreach (var (name, cache) in slicers)
        {
            if (slicersPart is null || !isOnePart)
            {
                slicersPart = worksheetPart.AddNewPart<SlicersPart>();
                slicersPart.Slicers = new X14.Slicers();
                slicerReferences.AppendChild(new X14.SlicerRef { Id = worksheetPart.GetIdOfPart(slicersPart) });
            }

            slicersPart.Slicers!.AppendChild(new X14.Slicer { Name = name, Cache = $"Slicer_{cache}", Caption = name, RowHeight = 241300 });
        }

        drawing ??= string.Concat(slicers.Select((slicer, i) => Anchor(Frame(i + 2, slicer.Name))));
        var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>();
        drawingsPart.WorksheetDrawing = new WorksheetDrawing(
            "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" + drawing + "</xdr:wsDr>");
        var worksheet = worksheetPart.Worksheet!;
        worksheet.InsertBefore(new Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) }, worksheet.Elements<TableParts>().First());
        worksheet.AppendChild(new WorksheetExtensionList(new WorksheetExtension(slicerReferences) { Uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" }));
    }

    private static string Anchor(string shapes)
    {
        return "<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
               $"<xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>{shapes}<xdr:clientData/></xdr:twoCellAnchor>";
    }

    private static string Frame(int id, string name)
    {
        return $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>" +
               "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2010/slicer\">" +
               $"<sle:slicer xmlns:sle=\"http://schemas.microsoft.com/office/drawing/2010/slicer\" name=\"{name}\"/></a:graphicData></a:graphic></xdr:graphicFrame>";
    }

    private static string Shape(int id, string name)
    {
        return $"<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>";
    }

    private static string Picture(int id, string name)
    {
        return $"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip/></xdr:blipFill><xdr:spPr/></xdr:pic>";
    }

    private static string Group(string name, string shapes)
    {
        return $"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{(name == "G" ? 7 : 8)}\" name=\"{name}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>{shapes}</xdr:grpSp>";
    }

    /// <summary>
    /// Create the alternate content that Excel writes for a slicer of a table. A program that does not know the slicer uses the fallback.
    /// </summary>
    private static string Alternate(string choice, string fallback)
    {
        return "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
               $"<mc:Choice xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\" Requires=\"sle15\">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>";
    }

    private static void AssertSlicers(XLWorkbook wb, string[] names, string[] caches = null, string[] shapes = null)
    {
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: false);
        AssertSavedSlicers(saved, names, caches, shapes);
    }

    private static void AssertSavedSlicers(Stream saved, string[] names, string[] caches = null, string[] shapes = null)
    {
        using var document = SpreadsheetDocument.Open(saved, false);
        var workbookPart = document.WorkbookPart!;
        var worksheetPart = workbookPart.WorksheetParts.Single(part => IsSheet(part, "Other"));

        var cacheNames = (caches ?? names).Select(name => $"Slicer_{name}").ToList();
        CollectionAssert.AreEquivalent(cacheNames, workbookPart.GetPartsOfType<SlicerCachePart>().Select(part => part.SlicerCacheDefinition!.Name!.Value));
        CollectionAssert.AreEquivalent(cacheNames, workbookPart.Workbook!.Descendants<X14.SlicerCache>().Select(reference => ((SlicerCachePart)workbookPart.GetPartById(reference.Id!)).SlicerCacheDefinition!.Name!.Value));
        CollectionAssert.AreEquivalent(cacheNames, workbookPart.Workbook.Descendants<DefinedName>().Select(name => name.Name!.Value));
        CollectionAssert.AreEquivalent(names, worksheetPart.SlicersParts.SelectMany(part => part.Slicers!.Elements<X14.Slicer>()).Select(slicer => slicer.Name!.Value));
        CollectionAssert.AreEquivalent(names, worksheetPart.Worksheet!.Descendants<X14.SlicerRef>().SelectMany(reference => ((SlicersPart)worksheetPart.GetPartById(reference.Id!)).Slicers!.Elements<X14.Slicer>()).Select(slicer => slicer.Name!.Value));
        Assert.AreEqual(names.Length > 0, workbookPart.Workbook.Descendants<WorkbookExtension>().Any());
        Assert.AreEqual(names.Length > 0, worksheetPart.Worksheet.Descendants<WorksheetExtension>().Any());

        // The save deletes a drawing without anchors.
        var anchors = worksheetPart.DrawingsPart?.WorksheetDrawing!.ChildElements.ToList() ?? [];
        CollectionAssert.AreEquivalent(shapes ?? names, anchors.SelectMany(anchor => anchor.Descendants<NonVisualDrawingProperties>()).Select(shape => shape.Name!.Value));
        Assert.IsTrue(anchors.All(anchor => anchor.Descendants<NonVisualDrawingProperties>().Any()));

        bool IsSheet(WorksheetPart part, string sheetName)
        {
            return workbookPart.Workbook!.Descendants<Sheet>().Single(sheet => sheet.Id == workbookPart.GetIdOfPart(part)).Name == sheetName;
        }
    }

    private static string GetColumnFormula(XLWorkbook wb, string tableName = "T")
    {
        string formula = null;
        ReadTable(wb, wb.Worksheets.SelectMany(ws => ws.Tables).Any(t => t.Name == tableName) ? tableName : "New", part =>
            formula = part.Table!.TableColumns!.Elements<TableColumn>().Single(c => c.Name == "c").CalculatedColumnFormula?.Text);
        return formula;
    }

    private static void ReadTable(XLWorkbook wb, string name, Action<TableDefinitionPart> read)
    {
        using var saved = new MemoryStream();
        wb.SaveAs(saved);
        using var document = SpreadsheetDocument.Open(saved, false);
        read(GetTablePart(document, name));
    }

    private static TableDefinitionPart GetTablePart(SpreadsheetDocument document, string name)
    {
        return document.WorkbookPart!.WorksheetParts.SelectMany(part => part.TableDefinitionParts).Single(part => part.Table!.Name == name);
    }
}
