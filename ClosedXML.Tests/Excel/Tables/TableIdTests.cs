using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;
using Font = DocumentFormat.OpenXml.Spreadsheet.Font;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using X15 = DocumentFormat.OpenXml.Office2013.Excel;

namespace ClosedXML.Tests.Excel.Tables;

/// <summary>
/// Tests of the ids and of the other attributes in the table part of a loaded workbook.
/// </summary>
[TestFixture]
internal class TableIdTests
{
    [Test]
    [Issue("192")]
    public void Save_keeps_ids_that_a_slicer_uses()
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, _ => { });
        using var savedAgain = LoadAndSave(saved, wb => wb.Worksheet("S1").Cell("A2").Value = 5);

        foreach (var stream in new[] { saved, savedAgain })
        {
            AssertTable(stream, "T", 7, ("a", 5), ("b", 9));
            using var document = SpreadsheetDocument.Open(stream, false);
            var slicer = document.WorkbookPart!.GetPartsOfType<SlicerCachePart>().Single().SlicerCacheDefinition!.Descendants<X15.TableSlicerCache>().Single();
            Assert.AreEqual(7, slicer.TableId!.Value);
            Assert.AreEqual(5, slicer.Column!.Value);
        }
    }

    [Test]
    [Issue("192")]
    public void New_table_does_not_get_the_id_of_a_table_on_a_later_sheet()
    {
        using var file = CreateWorkbook(table => table.Id = 1);

        using var saved = LoadAndSave(file, wb => AddTable(wb.AddWorksheet("First", 1), "New"));

        AssertTable(saved, "T", 1, ("a", 5), ("b", 9));
        AssertTable(saved, "New", 2, ("a", 1), ("b", 2));
    }

    [Test]
    [Issue("192")]
    public void New_table_does_not_get_the_id_of_a_deleted_table()
    {
        using var file = CreateWorkbook(table =>
        {
            table.Comment = "note";
            table.DataFormatId = 1;
        });

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            ws.Tables.Remove("T");
            ws.Range("A1:B3").CreateTable("New");
        });

        AssertTable(saved, "New", 8, ("a", 1), ("b", 2));
        using var document = SpreadsheetDocument.Open(saved, false);
        var newTable = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!;
        Assert.Null(newTable.Comment);
        Assert.Null(newTable.DataFormatId);
    }

    [Test]
    [Issue("192")]
    public void Changed_columns_keep_ids_and_new_columns_get_free_ids()
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            ws.Table("T").InsertColumnsAfter(1);
            ws.Column(2).InsertColumnsBefore(1);
            ws.Cell("B1").Value = "middle";
            ws.Cell("A1").Value = "renamed";
            ws.Cell("D1").Value = "last";
        });
        using var withoutColumn = LoadAndSave(saved, wb => wb.Worksheet("S1").Table("T").Field("last").Delete());

        AssertTable(saved, "T", 7, ("renamed", 5), ("middle", 10), ("b", 9), ("last", 11));
        AssertTable(withoutColumn, "T", 7, ("renamed", 5), ("middle", 10), ("b", 9));
    }

    [Test]
    [Issue("192")]
    public void Resize_and_hidden_header_row_keep_ids()
    {
        using var file = CreateWorkbook();

        using var resized = LoadAndSave(file, wb => wb.Worksheet("S1").Table("T").Resize("A1:C4"));
        using var withoutHeader = LoadAndSave(file, wb => wb.Worksheet("S1").Table("T").ShowHeaderRow = false);

        AssertTable(resized, "T", 7, ("a", 5), ("b", 9), ("Column3", 10));
        AssertTable(withoutHeader, "T", 7, ("a", 5), ("b", 9));
    }

    [Test]
    [Issue("192")]
    public void Copy_of_table_gets_new_ids()
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb =>
        {
            wb.Worksheet("S1").Table("T").CopyTo(wb.AddWorksheet("Before", 1));
            wb.Worksheet("S1").CopyTo("After");
        });

        using var document = SpreadsheetDocument.Open(saved, false);
        var tables = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Select(p => p.Table!).ToList();
        CollectionAssert.AreEquivalent(new uint[] { 7, 8, 9 }, tables.Select(t => t.Id!.Value));
        foreach (var copy in tables.Where(t => t.Id!.Value != 7))
            CollectionAssert.AreEqual(new uint[] { 1, 2 }, copy.TableColumns!.Elements<TableColumn>().Select(c => c.Id!.Value));
    }

    [Test]
    [Issue("192")]
    public void Save_replaces_ids_that_are_not_valid()
    {
        // Other producers can write an id two times, or the id 0. The file format does not permit them.
        using var file = CreateWorkbook(
            table =>
            {
                table.Id = 0;
                foreach (var column in table.TableColumns!.Elements<TableColumn>())
                    column.Id = uint.MaxValue;
            },
            wb => AddTable(wb.AddWorksheet("S2"), "Other"));

        using var saved = LoadAndSave(file, _ => { });

        AssertTable(saved, "T", 3, ("a", uint.MaxValue), ("b", 1));
        AssertTable(saved, "Other", 2, ("a", 1), ("b", 2));
    }

    [Test]
    [Issue("192")]
    public void Save_keeps_comment_alternative_text_and_formats()
    {
        using var file = CreateWorkbook(table =>
        {
            table.Comment = "note";
            table.HeaderRowFormatId = 3;
            table.DataFormatId = 2;
            table.TotalsRowFormatId = 1;
            table.HeaderRowBorderFormatId = 0;
            table.BorderFormatId = 1;
            table.TotalsRowBorderFormatId = 100;
            table.AddNamespaceDeclaration("x14", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main");
            table.AppendChild(new TableExtensionList(new TableExtension(new X14.Table { AltText = "ALT" }) { Uri = "{504A1905-F514-4f6f-8877-14C23A59335A}" }));
        });

        // The conditional format has the first differential format in the saved file.
        using var saved = LoadAndSave(file, wb => wb.Worksheet("S1").Range("D1:D2").AddConditionalFormat().WhenGreaterThan(1).Font.SetItalic());
        using var savedAgain = LoadAndSave(saved, wb => wb.Worksheet("S1").Table("T").Name = "Renamed");

        foreach (var stream in new[] { saved, savedAgain })
        {
            using var document = SpreadsheetDocument.Open(stream, false);
            var table = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!;
            Assert.AreEqual("note", table.Comment!.Value);
            Assert.AreEqual("ALT", table.Descendants<X14.Table>().Single().AltText!.Value);

            var formats = document.WorkbookPart.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!.Elements<DifferentialFormat>().ToList();
            Assert.AreEqual(13, GetFontSize(table.HeaderRowFormatId));
            Assert.AreEqual(12, GetFontSize(table.DataFormatId));
            Assert.AreEqual(11, GetFontSize(table.TotalsRowFormatId));
            Assert.AreEqual(10, GetFontSize(table.HeaderRowBorderFormatId));
            Assert.AreEqual(11, GetFontSize(table.BorderFormatId));
            Assert.Null(table.TotalsRowBorderFormatId);

            double GetFontSize(UInt32Value id) => formats[(int)id.Value].Font!.GetFirstChild<FontSize>()!.Val!.Value;
        }
    }

    /// <summary>
    /// Creates a workbook with the table T on the sheet S1 and a slicer of the column a. The table has the id 7, and
    /// its columns have the ids 5 and 9. The styles have differential formats with the font sizes 10 to 13.
    /// </summary>
    private static MemoryStream CreateWorkbook(Action<Table> changeTable = null, Action<XLWorkbook> changeWorkbook = null)
    {
        var ms = new MemoryStream();
        using (var wb = new XLWorkbook())
        {
            AddTable(wb.AddWorksheet("S1"), "T");
            changeWorkbook?.Invoke(wb);
            wb.SaveAs(ms);
        }

        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var workbookPart = document.WorkbookPart!;
            var stylesheet = workbookPart.WorkbookStylesPart!.Stylesheet!;
            stylesheet.DifferentialFormats = new DifferentialFormats(
                Enumerable.Range(10, 4).Select(size => new DifferentialFormat(new Font(new FontSize { Val = size }))));

            var slicerCachePart = workbookPart.AddNewPart<SlicerCachePart>();
            slicerCachePart.SlicerCacheDefinition = new X14.SlicerCacheDefinition(
                new X14.SlicerCacheDefinitionExtensionList(
                    new SlicerCacheDefinitionExtension(new X15.TableSlicerCache { TableId = 7, Column = 5 }) { Uri = "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" }))
            {
                Name = "Slicer_a",
                SourceName = "a"
            };

            var table = workbookPart.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Select(p => p.Table!).Single(t => t.Name == "T");
            table.Id = 7;
            var columns = table.TableColumns!.Elements<TableColumn>().ToList();
            columns[0].Id = 5;
            columns[1].Id = 9;
            changeTable?.Invoke(table);
        }

        return ms;
    }

    private static void AddTable(IXLWorksheet ws, string name)
    {
        ws.Cell("A1").InsertData(new object[] { new object[] { "a", "b" }, new object[] { 1, 2 }, new object[] { 3, 4 } });
        ws.Range("A1:B3").CreateTable(name);
    }

    private static MemoryStream LoadAndSave(Stream file, Action<XLWorkbook> change)
    {
        file.Position = 0;
        using var wb = new XLWorkbook(file);
        change(wb);
        var saved = new MemoryStream();
        wb.SaveAs(saved, validate: false);
        return saved;
    }

    private static void AssertTable(Stream file, string name, uint id, params (string Name, uint Id)[] columns)
    {
        file.Position = 0;
        using var document = SpreadsheetDocument.Open(file, false);
        var table = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Select(p => p.Table!).Single(t => t.Name == name);
        Assert.AreEqual(id, table.Id!.Value);
        CollectionAssert.AreEqual(columns, table.TableColumns!.Elements<TableColumn>().Select(c => (c.Name!.Value, c.Id!.Value)));
    }
}
