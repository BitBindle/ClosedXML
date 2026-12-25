using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing.Spreadsheet;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using A = DocumentFormat.OpenXml.Drawing;
using FromMarker = DocumentFormat.OpenXml.Drawing.Spreadsheet.FromMarker;
using ToMarker = DocumentFormat.OpenXml.Drawing.Spreadsheet.ToMarker;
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
        ("insert of a row above the data", "A2*$E$6", ws => ws.Row(2).InsertRowsAbove(1), "A2*$E$7"),
        ("delete of the first data row", "A2*$E$6", ws => ws.Row(2).Delete(), "A2*$E$5"),
        ("delete of the other data rows", "A2*$E$6", ws => ws.Rows(3, 4).Delete(), "A2*$E$4"),
        ("insert of a column", "A2*$E$6", ws => ws.Column(2).InsertColumnsBefore(1), "A2*$F$6"),
        ("insert of cells in the first data row", "A2*$E$6", ws => ws.Range("B2:B2").InsertColumnsBefore(1), "A2*$E$6"),
        ("change of an other sheet", "A2*Other!$G$2", ws => ws.Workbook.Worksheet("Other").Row(1).InsertRowsAbove(1), "A2*Other!$G$3"),
        ("new name of a sheet", "A2*Other!$G$2", ws => ws.Workbook.Worksheet("Other").Name = "New name", "A2*'New name'!$G$2"),
        ("new name of a column", "T[[#This Row],[a]]*2", ws => ws.Table("T").Field("a").Name = "x[1]", "T[[#This Row],[x'[1']]]*2"),
        ("new header cells", "T[[#This Row],[a]]-T[[#This Row],[b]]", ws => ws.Cell("A1").InsertData(new[] { ("b", "a") }), "T[[#This Row],[b]]-T[[#This Row],[a]]"),
        ("new name of the table", "SUM(T[a],T[[#This Row],[b]],T[#Totals])", ws => ws.Table("T").Name = "New", "SUM(New[a],New[[#This Row],[b]],New[#Totals])"),
        ("new column of an other table", "SUM(Other[x])", ws => ws.Workbook.Table("Other").Field(0).Name = "y", "SUM(Other[y])"),
        ("delete of a column", "T[[#This Row],[a]]*2", ws => ws.Table("T").Field("a").Delete(), "#REF!*2"),
        ("delete of one of two columns", "SUM(T[[#This Row],[a]:[b]])", ws => ws.Table("T").Field("a").Delete(), "SUM(T[[#This Row],[b]])"),
        ("delete of an other table", "SUM(Other[x])", ws => ws.Workbook.Worksheet("Other").Tables.Remove("Other"), "SUM(#REF!)"),
        ("delete of the sheet of an other table", "SUM(Other[x])", ws => ws.Workbook.Worksheet("Other").Delete(), "SUM(#REF!)"),
        ("unknown table", "SUM(Unknown[x],T[unknown])", ws => ws.Table("T").Field("a").Name = "x", "SUM(Unknown[x],T[unknown])"),
        ("sort of the columns", "A2*2", ws => ws.Range("B1:C4").SortLeftToRight(XLSortOrder.Descending), "#REF!*2"),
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
    public void Copy_of_a_table_to_an_other_workbook_keeps_the_names_of_the_other_tables()
    {
        using var file = CreateFile("SUM(T[a],Other[x])");
        using var wb = new XLWorkbook(file);
        using var otherWorkbook = new XLWorkbook();

        wb.Table("T").CopyTo(otherWorkbook.AddWorksheet());

        Assert.AreEqual("SUM(T[a],Other[x])", GetColumnFormula(otherWorkbook));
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
    [TestCase("copy to an other workbook")]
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
            var target = change == "copy to an other workbook" ? otherWorkbook : wb;
            var copy = change switch
            {
                "copy of the sheet" => wb.Worksheet("S").CopyTo("Copy").Tables.First(),
                "copy of the table" => wb.Table("T").CopyTo(wb.AddWorksheet("Copy")),
                "copy to an other workbook" => wb.Table("T").CopyTo(otherWorkbook.AddWorksheet()),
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
        using var file = CreateFile(null, change: AddSlicers);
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
        using var file = CreateFile(null, change: AddSlicers);
        using var wb = new XLWorkbook(file);

        wb.Table("T").Field("a").Name = "new";
        wb.Table("T").Field("b").Delete();

        AssertSlicers(wb, ["a", "x"]);
    }

    [Test]
    [Issue("243")]
    public void Failed_save_to_an_other_file_keeps_the_defined_name_of_a_slicer()
    {
        using var file = CreateFile(null, change: AddSlicers);
        using var wb = new XLWorkbook(file);
        wb.Table("T").Field("a").Delete();

        using var readOnlyStream = new MemoryStream(new byte[10], writable: false);
        Assert.Catch(() => wb.SaveAs(readOnlyStream));

        Assert.IsTrue(wb.DefinedNames.Contains("Slicer_x"));
        AssertSlicers(wb, ["x"]);
    }

    [TestCase("cell", "Column1", "b", "c")]
    [TestCase("range", "Column1", "Column2", "c")]
    [TestCase("row", "Column1", "Column2", "Column3")]
    [TestCase("sheet", "Column1", "Column2", "Column3")]
    [TestCase("formats", "a", "b", "c")]
    [TestCase("sort", "x1", "y1", "z1")]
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
            case "sheet":
                ws.Clear(XLClearOptions.Contents);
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
    /// Adds a slicer of the column <c>a</c> and a slicer of the table <c>Other</c>. Both are on the sheet <c>Other</c>.
    /// </summary>
    private static void AddSlicers(TableDefinitionPart part)
    {
        var workbookPart = ((SpreadsheetDocument)part.OpenXmlPackage).WorkbookPart!;
        var otherTable = GetTablePart((SpreadsheetDocument)part.OpenXmlPackage, "Other");
        var worksheetPart = workbookPart.WorksheetParts.Single(sheet => sheet.TableDefinitionParts.Contains(otherTable));
        var workbook = workbookPart.Workbook!;
        workbook.DefinedNames ??= new DefinedNames();

        var cacheReferences = new X15.SlicerCaches();
        var slicerReferences = new X14.SlicerList();
        var drawing = new WorksheetDrawing();
        foreach (var (name, table) in new[] { ("a", part.Table!), ("x", otherTable.Table!) })
        {
            var cachePart = workbookPart.AddNewPart<SlicerCachePart>();
            var tableCache = new X15.TableSlicerCache { TableId = table.Id, Column = table.TableColumns!.Elements<TableColumn>().First().Id };
            cachePart.SlicerCacheDefinition = new X14.SlicerCacheDefinition(
                new X14.SlicerCacheDefinitionExtensionList(new SlicerCacheDefinitionExtension(tableCache) { Uri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" }))
            {
                Name = $"Slicer_{name}",
                SourceName = name
            };
            cacheReferences.AppendChild(new X14.SlicerCache { Id = workbookPart.GetIdOfPart(cachePart) });
            workbook.DefinedNames.AppendChild(new DefinedName("#N/A") { Name = $"Slicer_{name}" });

            var slicersPart = worksheetPart.AddNewPart<SlicersPart>();
            slicersPart.Slicers = new X14.Slicers(new X14.Slicer { Name = name, Cache = $"Slicer_{name}", Caption = name, RowHeight = 241300 });
            slicerReferences.AppendChild(new X14.SlicerRef { Id = worksheetPart.GetIdOfPart(slicersPart) });

            drawing.AppendChild(new TwoCellAnchor(
                new FromMarker(new ColumnId("4"), new ColumnOffset("0"), new RowId("1"), new RowOffset("0")),
                new ToMarker(new ColumnId("6"), new ColumnOffset("0"), new RowId("9"), new RowOffset("0")),
                new GraphicFrame(
                    new NonVisualGraphicFrameProperties(
                        new NonVisualDrawingProperties { Id = table.Id!.Value + 1, Name = name },
                        new NonVisualGraphicFrameDrawingProperties()),
                    new Transform(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = 0, Cy = 0 }),
                    new A.Graphic(new A.GraphicData(new DocumentFormat.OpenXml.Office2010.Drawing.Slicer.Slicer { Name = name }) { Uri = "http://schemas.microsoft.com/office/drawing/2010/slicer" }))
                { Macro = "" },
                new ClientData()));
        }

        workbook.AppendChild(new WorkbookExtensionList(new WorkbookExtension(cacheReferences) { Uri = "{46BE6895-7355-4a93-B00E-2C351335B9C9}" }));

        var drawingsPart = worksheetPart.AddNewPart<DrawingsPart>();
        drawingsPart.WorksheetDrawing = drawing;
        var worksheet = worksheetPart.Worksheet!;
        worksheet.InsertBefore(new Drawing { Id = worksheetPart.GetIdOfPart(drawingsPart) }, worksheet.Elements<TableParts>().First());
        worksheet.AppendChild(new WorksheetExtensionList(new WorksheetExtension(slicerReferences) { Uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" }));
    }

    private static void AssertSlicers(XLWorkbook wb, string[] names)
    {
        using var saved = new MemoryStream();
        wb.SaveAs(saved, validate: false);
        using var document = SpreadsheetDocument.Open(saved, false);
        var workbookPart = document.WorkbookPart!;
        var worksheetPart = workbookPart.WorksheetParts.Single(part => part.Worksheet!.Descendants<TablePart>().Count() < 2 && IsSheet(part, "Other"));

        var cacheNames = names.Select(name => $"Slicer_{name}").ToList();
        CollectionAssert.AreEquivalent(cacheNames, workbookPart.GetPartsOfType<SlicerCachePart>().Select(part => part.SlicerCacheDefinition!.Name!.Value));
        CollectionAssert.AreEquivalent(cacheNames, workbookPart.Workbook!.Descendants<X14.SlicerCache>().Select(reference => ((SlicerCachePart)workbookPart.GetPartById(reference.Id!)).SlicerCacheDefinition!.Name!.Value));
        CollectionAssert.AreEquivalent(cacheNames, workbookPart.Workbook.Descendants<DefinedName>().Select(name => name.Name!.Value));
        CollectionAssert.AreEquivalent(names, worksheetPart.SlicersParts.SelectMany(part => part.Slicers!.Elements<X14.Slicer>()).Select(slicer => slicer.Name!.Value));
        CollectionAssert.AreEquivalent(names, worksheetPart.Worksheet!.Descendants<X14.SlicerRef>().Select(reference => ((SlicersPart)worksheetPart.GetPartById(reference.Id!)).Slicers!.Elements<X14.Slicer>().Single().Name!.Value));
        CollectionAssert.AreEquivalent(names, worksheetPart.DrawingsPart?.WorksheetDrawing!.Descendants<NonVisualDrawingProperties>().Select(shape => shape.Name!.Value) ?? []);
        Assert.AreEqual(names.Length > 0, workbookPart.Workbook.Descendants<WorkbookExtension>().Any());
        Assert.AreEqual(names.Length > 0, worksheetPart.Worksheet.Descendants<WorksheetExtension>().Any());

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
