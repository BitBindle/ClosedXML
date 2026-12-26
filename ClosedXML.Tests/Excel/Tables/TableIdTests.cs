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
    [Issue("317")]
    public void New_name_of_a_table_keeps_the_ids_that_a_slicer_uses()
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb => wb.Table("T").Name = "V");

        AssertTable(saved, "V", 7, ("a", 5), ("b", 9));
        using var document = SpreadsheetDocument.Open(saved, false);
        var slicer = document.WorkbookPart!.GetPartsOfType<SlicerCachePart>().Single().SlicerCacheDefinition!.Descendants<X15.TableSlicerCache>().Single();
        Assert.AreEqual((7, 5), ((int)slicer.TableId!.Value, (int)slicer.Column!.Value));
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

    private static readonly (string Name, Action<IXLWorksheet> Change, (string Name, uint Id)[] Columns)[] HeaderChanges =
    [
        ("value of a cell", ws => ws.Cell("A1").Value = "renamed", [("renamed", 5), ("b", 9)]),
        ("change of the case", ws => ws.Cell("A1").Value = "A", [("A", 5), ("b", 9)]),
        ("number", ws => ws.Cell("B1").Value = 5, [("a", 5), ("5", 9)]),
        ("all header cells", ws => ws.Cell("A1").InsertData(new object[] { new object[] { "x", "y" }, new object[] { 1, 2 } }), [("x", 5), ("y", 9)]),
        ("exchange of all names in one step", ws => ws.Cell("A1").InsertData(new object[] { new object[] { "b", "a" } }), [("b", 5), ("a", 9)]),
        ("old name of the next column in one step", ws => ws.Cell("A1").InsertData(new object[] { new object[] { "b", "c" } }), [("b", 5), ("c", 9)]),
        ("empty header cells", ws => ws.Cell("A1").InsertData(new object[] { new object[] { Blank.Value, Blank.Value } }), [("Column1", 5), ("Column2", 9)]),
        ("inserted table data", ws => ws.Cell("B1").InsertData(new[] { "y", "1" }), [("a", 5), ("y", 9)]),
        ("copy of a cell", ws =>
        {
            ws.Cell("D1").Value = "copied";
            ws.Cell("A1").CopyFrom("D1");
        }, [("copied", 5), ("b", 9)]),
        ("copy of a cell before an insert of a row", ws =>
        {
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);
            ws.Cell("D1").Value = "copied";
            ws.Cell("A1").CopyFrom("D1");
            ws.Row(1).InsertRowsAbove(1);
        }, [("copied", 5), ("b", 9)]),
        ("copy of a cell before an insert of a column", ws =>
        {
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);
            ws.Cell("D1").Value = "copied";
            ws.Cell("A1").CopyFrom("D1");
            ws.Column(2).InsertColumnsBefore(1);
        }, [("copied", 5), ("Column2", 10), ("b", 9)]),
        ("copy of a range before a new size", ws =>
        {
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);
            ws.Cell("F1").Value = "copied";
            ws.Cell("G1").Value = "B";
            ws.Range("F1:G1").CopyTo(ws.Cell("A1"));
            ws.Table("T").Resize("A1:C3");
        }, [("copied", 5), ("B", 9), ("Column3", 10)]),
        ("insert of a row", ws =>
        {
            ws.Row(1).InsertRowsAbove(1);
            ws.Cell("A2").Value = "renamed";
        }, [("renamed", 5), ("b", 9)]),
        ("insert of a column before the table", ws =>
        {
            ws.Column(1).InsertColumnsBefore(1);
            ws.Cell("B1").Value = "renamed";
        }, [("renamed", 5), ("b", 9)]),
        ("insert of a column in the table", ws =>
        {
            ws.Column(2).InsertColumnsBefore(1);
            ws.Cell("C1").Value = "renamed";
        }, [("a", 5), ("Column2", 10), ("renamed", 9)]),
        ("delete of a column", ws =>
        {
            ws.Column(1).Delete();
            ws.Cell("A1").Value = "renamed";
        }, [("renamed", 9)]),
        ("delete and insert of a column after a read of the fields", ws =>
        {
            Assert.AreEqual("b", ws.Table("T").Field(1).Name);
            ws.Column(2).Delete();
            ws.Table("T").InsertColumnsAfter(1);
        }, [("a", 5), ("Column2", 10)]),
        ("delete and insert of a column", ws =>
        {
            ws.Column(2).Delete();
            ws.Table("T").InsertColumnsAfter(1);
            ws.Cell("D1").Value = "copied";
            ws.Cell("B1").CopyFrom("D1");
        }, [("a", 5), ("copied", 10)]),
        ("new last column with the name of the deleted column", ws =>
        {
            ws.Cell("B1").Value = "Column2";
            ws.Column(2).Delete();
            ws.Table("T").InsertColumnsAfter(1);
        }, [("a", 5), ("Column2", 10)]),
        ("new column in the table with the name of the deleted column", ws =>
        {
            ws.Table("T").InsertColumnsAfter(1);
            ws.Cell("B1").Value = "Column2";
            ws.Column(2).Delete();
            ws.Column(2).InsertColumnsBefore(1);
        }, [("a", 5), ("Column2", 10), ("Column3", 11)]),
        ("copy of the name of a deleted column", ws =>
        {
            ws.Cell("F1").Value = "a";
            ws.Column(1).Delete();
            ws.Cell("A1").CopyFrom("E1");
        }, [("a", 9)]),
        ("copy of the name of a different column after an insert of a column", ws =>
        {
            ws.Cell("F1").Value = "b";
            ws.Cell("G1").Value = "x";
            ws.Column(1).InsertColumnsBefore(1);
            ws.Range("G1:H1").CopyTo(ws.Cell("B1"));
        }, [("b", 5), ("x", 9)]),
        ("copy of the name of a different column after an insert of a column in the table", ws =>
        {
            ws.Cell("F1").Value = "b";
            ws.Column(2).InsertColumnsBefore(1);
            ws.Cell("C1").Value = "c";
            ws.Cell("A1").CopyFrom("G1");
        }, [("b", 5), ("Column2", 10), ("c", 9)]),
        ("delete of a column after a delete without the table", ws =>
        {
            var table = ws.Table("T");
            table.InsertColumnsAfter(1);
            Assert.AreEqual("Column3", table.Fields.Last().Name);
            ws.Tables.Remove("T");
            ws.Column(1).Delete();
            ws.Tables.Add(table);
            ws.Column(2).Delete();
        }, [("b", 9)]),
        ("correction of equal names", ws =>
        {
            // Two equal names are not valid. The last write corrects the header row.
            var table = ws.Table("T");
            ws.Tables.Remove("T");
            ws.Cell("A1").Value = "b";
            ws.Tables.Add(table);
            ws.Cell("B1").Value = "c";
        }, [("b", 5), ("c", 9)]),
        ("copy of the name of the next column", ws => ws.Cell("A1").CopyFrom("B1"), [("b2", 5), ("b", 9)]),
        ("copy of the name of the next column after a read of the fields", ws =>
        {
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);
            ws.Cell("A1").CopyFrom("B1");
            ws.Cell("B1").Value = "c";
        }, [("b2", 5), ("c", 9)]),
        ("copy of an empty cell after a read of the fields", ws =>
        {
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);
            ws.Cell("A1").CopyFrom("F1");
            ws.Cell("B1").Value = "c";
        }, [("Column1", 5), ("c", 9)]),
        ("empty cell beside a cell with the name of an empty cell", ws =>
        {
            ws.Cell("B1").Value = "Column1";
            ws.Cell("A1").Value = Blank.Value;
        }, [("Column2", 5), ("Column1", 9)]),
        ("empty value beside a value with the name of an empty cell", ws => ws.Cell("A1").InsertData(new object[] { new object[] { Blank.Value, "Column1" } }), [("Column2", 5), ("Column1", 9)]),
        ("copy of a range with the old name of the next column", ws =>
        {
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);
            ws.Cell("F1").Value = "b";
            ws.Cell("G1").Value = "x";
            ws.Range("F1:G1").CopyTo(ws.Cell("A1"));
        }, [("b", 5), ("x", 9)]),
        ("exchange of all names with a copy of a range", ws =>
        {
            ws.Cell("F1").Value = "b";
            ws.Cell("G1").Value = "a";
            ws.Range("F1:G1").CopyTo(ws.Cell("A1"));
        }, [("b", 5), ("a", 9)]),
        ("change between a removal of the table and its return", ws =>
        {
            var table = ws.Table("T");
            Assert.AreEqual("a", table.Fields.First().Name);
            ws.Tables.Remove("T");
            ws.Cell("A1").Value = "renamed";
            ws.Tables.Add(table);
        }, [("renamed", 5), ("b", 9)])
    ];

    private static readonly TestCaseData[] HeaderChangeCases = HeaderChanges
        .Select(change => new TestCaseData(change.Change, change.Columns).SetArgDisplayNames(change.Name))
        .ToArray();

    [TestCaseSource(nameof(HeaderChangeCases))]
    [Issue("192")]
    public void First_change_of_the_header_row_after_load_keeps_ids(Action<IXLWorksheet> change, (string Name, uint Id)[] columns)
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb => change(wb.Worksheet("S1")));

        AssertTable(saved, "T", 7, columns);
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("192")]
    public void Name_of_a_different_column_does_not_change_the_fields(bool readFields)
    {
        using var file = CreateWorkbook();
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        if (readFields)
            Assert.AreEqual("a", ws.Table("T").Field(0).Name);

        Assert.Throws<ArgumentException>(() => ws.Cell("A1").InsertData(new[] { "b" }));

        CollectionAssert.AreEqual(new[] { "a", "b" }, ws.Table("T").Fields.Select(f => f.Name));
    }

    [Test]
    [Issue("192")]
    public void Copy_of_a_formula_to_a_header_cell_does_not_change_the_formula()
    {
        using var file = CreateWorkbook();
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        Assert.AreEqual("a", ws.Table("T").Field(0).Name);

        ws.Cell("D1").FormulaA1 = "1+1";
        ws.Cell("A1").CopyFrom("D1");
        Assert.AreEqual("1+1", ws.Cell("A1").FormulaA1);
    }

    [TestCase(true)]
    [TestCase(false)]
    [Issue("192")]
    public void Change_of_a_cell_after_an_insert_moved_a_table_out_of_the_sheet_does_not_throw(bool showHeaderRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("D1").Value = "copied";
        ws.Range("A1048575:B1048576").CreateTable("T").ShowHeaderRow = showHeaderRow;
        ws.Row(2).InsertRowsAbove(5);

        ws.Column(1).InsertColumnsBefore(1);
        ws.Cell("D1").CopyFrom("E1");
        ws.Cell("D2").Value = "value";
        ws.Cell("D3").InsertData(new[] { "inserted" });

        Assert.AreEqual(new XLCellValue[] { "copied", "value", "inserted" }, ws.Cells("D1:D3").Select(c => c.Value));
    }

    [Test]
    [Issue("192")]
    public void Write_of_a_header_cell_corrects_equal_names_of_a_new_table()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new object[] { new object[] { "a", "a" }, new object[] { 1, 2 } });
        var table = ws.Range("A1:B2").CreateTable("T");

        ws.Cell("B1").Value = "b";

        CollectionAssert.AreEqual(new[] { "a", "b" }, table.Fields.Select(f => f.Name));
    }

    [Test]
    [Issue("192")]
    public void Write_to_a_data_cell_does_not_allocate_memory_for_the_table()
    {
        using var file = CreateWorkbook();
        using var wb = new XLWorkbook(file);
        var table = (XLTable)wb.Worksheet("S1").Table("T");
        var dataCell = new Area(2, 1, 2, 1);
        table.IsHeaderRowIn(dataCell);

        var before = GC.GetAllocatedBytesForCurrentThread();
        for (var i = 0; i < 100; i++)
            table.IsHeaderRowIn(dataCell);

        var allocatedBytes = GC.GetAllocatedBytesForCurrentThread() - before;
        Assert.AreEqual(0, allocatedBytes);
    }

    [Test]
    [Issue("192")]
    public void Change_of_the_header_row_after_load_keeps_formats_and_totals_row_function()
    {
        using var file = CreateWorkbook(table =>
        {
            table.Reference = "A1:B4";
            table.TotalsRowCount = 1;
            table.TableColumns!.Elements<TableColumn>().First().TotalsRowFunction = TotalsRowFunctionValues.Sum;
            table.TableColumns.Elements<TableColumn>().First().DataFormatId = 2;
        });

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            ws.Cell("D1").Value = "copied";
            ws.Cell("A1").CopyFrom("D1");
            Assert.AreEqual("SUBTOTAL(109,[copied])", ws.Cell("A4").FormulaA1);
        });

        using var document = SpreadsheetDocument.Open(saved, false);
        var column = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!.TableColumns!.Elements<TableColumn>().First();
        Assert.AreEqual(("copied", 5), (column.Name!.Value, column.Id!.Value));
        Assert.AreEqual(TotalsRowFunctionValues.Sum, column.TotalsRowFunction!.Value);
        Assert.NotNull(column.DataFormatId);
    }

    private static readonly TestCaseData[] CopiedTotals = new (string Name, Action<IXLCell> SetTotal, string Label, string Function)[]
    {
        ("number", cell => cell.Value = 100, null, null),
        ("text", cell => cell.Value = "total", "total", null),
        ("blank", cell => cell.Value = Blank.Value, null, null),
        ("formula", cell => cell.FormulaA1 = "AVERAGE(F2:F3)", null, "custom"),
        ("formula of the function", cell => cell.FormulaA1 = "SUBTOTAL(109,T[a])", null, "sum")
    }.SelectMany(total => new[] { "copy", "copy with an empty header", "return of the table" }.Select(change =>
        new TestCaseData(total.SetTotal, change, total.Label, total.Function).SetArgDisplayNames(total.Name, change))).ToArray();

    [TestCaseSource(nameof(CopiedTotals))]
    [Issue("192")]
    public void New_contents_of_the_header_row_and_the_totals_row_stay(Action<IXLCell> setTotal, string change, string label, string function)
    {
        using var file = CreateWorkbook(table =>
        {
            table.Reference = "A1:B4";
            table.TotalsRowCount = 1;
            table.TableColumns!.Elements<TableColumn>().First().TotalsRowFunction = TotalsRowFunctionValues.Sum;
        });

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            var table = ws.Table("T");
            ws.Cell("F1").Value = change == "copy with an empty header" ? Blank.Value : "x";
            ws.Cell("G1").Value = "y";
            setTotal(ws.Cell("F4"));
            if (change == "return of the table")
                ws.Tables.Remove("T");

            ws.Range("F1:G4").CopyTo(ws.Cell("A1"));
            if (change == "return of the table")
                ws.Tables.Add(table);

            // The function has the old name, so only the read of the name changes its formula.
            var (value, formula) = (ws.Cell("A4").Value, ws.Cell("A4").FormulaA1);
            Assert.AreEqual("y", table.Field(1).Name);
            if (function == "sum")
                Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field(0).TotalsRowFunction);
            else
                Assert.AreEqual((value, formula), (ws.Cell("A4").Value, ws.Cell("A4").FormulaA1));
        });

        using var document = SpreadsheetDocument.Open(saved, false);
        var column = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!.TableColumns!.Elements<TableColumn>().First();
        Assert.AreEqual((5, label, function), (column.Id!.Value, column.TotalsRowLabel?.Value, column.TotalsRowFunction?.InnerText));
    }

    private static readonly TestCaseData[] HeaderChangesBeforeCalculation = new (string Name, Action<IXLWorksheet> Change)[]
    {
        ("copy of an empty cell", ws => ws.Cell("A1").CopyFrom("G1")),
        ("copy of a formula", ws =>
        {
            ws.Cell("G1").FormulaA1 = "\"new\"&1";
            Assert.AreEqual("new1", ws.Cell("G1").Value);
            ws.Cell("A1").CopyFrom("G1");
        }),
        ("change of a removed table", ws =>
        {
            var table = ws.Table("T");
            ws.Tables.Remove("T");
            ws.Cell("A1").Value = "renamed";
            ws.Tables.Add(table);
        }),
        ("clear and move of the header cell", ws =>
        {
            ws.Cell("A1").Clear();
            ws.Range("A1:B1").InsertRowsAbove(1);
            ws.Range("A1:B1").Delete(XLShiftDeletedCells.ShiftCellsUp);
        })
    }.SelectMany(change => new[] { "A4", "E9" }.Select(cell => new TestCaseData(change.Change, cell).SetArgDisplayNames(change.Name, cell))).ToArray();

    [TestCaseSource(nameof(HeaderChangesBeforeCalculation))]
    [Issue("192")]
    public void Calculation_after_a_change_of_the_header_row_calculates_all_formulas(Action<IXLWorksheet> change, string firstCell)
    {
        using var wb = new XLWorkbook();
        var ws = CreateTableWithTotal(wb, XLTotalsRowFunction.Sum).Worksheet;
        ws.Cell("E9").FormulaA1 = "1+2";
        change(ws);

        // The first read starts the calculation of all formulas.
        var firstValue = ws.Cell(firstCell).Value;

        Assert.AreEqual(3, ws.Cell("E9").Value);
        Assert.AreEqual(firstValue, ws.Cell(firstCell).Value);
        _ = ws.Table("T").Field(0).Name;
        Assert.AreEqual(4, ws.Cell("A4").Value);
    }

    [Test]
    [Issue("192")]
    public void Calculation_does_not_change_the_header_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) }).CreateTable("T");
        Assert.AreEqual("a", table.Field(0).Name);
        ws.Cell("A1").CopyFrom("G1");
        ws.Cell("E8").FormulaA1 = "SUM(T[Column1])";
        ws.Cell("E9").FormulaA1 = "IF(ISBLANK(A1),SUM(T[b]),0)";

        Assert.AreEqual((4, 6), ((double)ws.Cell("E8").Value, (double)ws.Cell("E9").Value));
        Assert.IsTrue(ws.Cell("A1").Value.IsBlank);

        // The read of the fields puts the name in the cell. Then the formula must have its new value.
        Assert.AreEqual("Column1", table.Field(0).Name);
        Assert.AreEqual((4, 0), ((double)ws.Cell("E8").Value, (double)ws.Cell("E9").Value));
    }

    private static readonly TestCaseData[] HeaderChangesAfterTotal = new (string Name, Action<IXLWorksheet> Change)[]
    {
        ("copy", ws => ws.Cell("A1").CopyFrom("G1")),
        ("write", ws => ws.Cell("A1").Value = "x"),
        ("name", ws => ws.Table("T").Field(0).Name = "x"),
        ("clear", ws =>
        {
            ws.Cell("A1").Clear();
            ws.Row(1).InsertRowsAbove(1);
            ws.Row(1).Delete();
        })
    }.Select(change => new TestCaseData(change.Change).SetArgDisplayNames(change.Name)).ToArray();

    [TestCaseSource(nameof(HeaderChangesAfterTotal))]
    [Issue("192")]
    public void New_name_does_not_change_a_total_that_code_changed(Action<IXLWorksheet> changeHeader)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotal(wb, XLTotalsRowFunction.Sum);
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        var ws = table.Worksheet;
        ws.Cell("F4").Value = 100;
        ws.Cell("G1").Value = "x";

        ws.Cell("A4").FormulaA1 = "AVERAGE(A2:A3)";
        ws.Cell("B4").CopyFrom("F4");
        changeHeader(ws);

        CollectionAssert.AreEqual(new[] { XLTotalsRowFunction.Custom, XLTotalsRowFunction.None }, table.Fields.Select(f => f.TotalsRowFunction));
        Assert.AreEqual("100", table.Field("b").TotalsRowLabel);
        Assert.AreEqual(("AVERAGE(A2:A3)", 100), (ws.Cell("A4").FormulaA1, (double)ws.Cell("B4").Value));
    }

    [Test]
    [Issue("192")]
    public void Copy_over_a_total_after_an_unread_change_of_the_columns_changes_the_field()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotal(wb, XLTotalsRowFunction.Sum);
        var ws = table.Worksheet;
        ws.Cell("F1").Value = "label";
        table.Resize("A1:C4");
        ws.Column(1).InsertColumnsBefore(1);

        ws.Cell("B4").CopyFrom("G1");

        Assert.AreEqual((XLTotalsRowFunction.None, "label"), (table.Field("a").TotalsRowFunction, table.Field("a").TotalsRowLabel));
    }

    [Test]
    [Issue("192")]
    public void New_column_gets_the_total_of_its_totals_cell([Values] bool isFormula)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotal(wb, XLTotalsRowFunction.Sum);
        var ws = table.Worksheet;
        if (isFormula)
            ws.Cell("G1").FormulaA1 = "1+2";
        else
            ws.Cell("G1").Value = "label";

        ws.Column(2).InsertColumnsBefore(1);
        ws.Cell("B4").CopyFrom("H1");

        var field = table.Field(1);
        Assert.AreEqual(isFormula ? (XLTotalsRowFunction.Custom, null) : (XLTotalsRowFunction.None, "label"), (field.TotalsRowFunction, field.TotalsRowLabel));
        Assert.AreEqual(XLTotalsRowFunction.Sum, table.Field("a").TotalsRowFunction);
    }

    [Test]
    [Issue("192")]
    public void Removed_table_outside_the_sheet_cannot_come_back([Values] bool hasHeaderRow)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var range = ws.Range(XLHelper.MaxRowNumber - 2, 1, XLHelper.MaxRowNumber, 2);
        range.Clear();
        var table = range.CreateTable("T");
        table.ShowHeaderRow = hasHeaderRow;
        ws.Tables.Remove("T");
        ws.Row(1).InsertRowsAbove(5);

        // The save of a table without cells is not possible.
        var exception = Assert.Throws<InvalidOperationException>(() => ws.Tables.Add(table));
        Assert.AreEqual("The table 'T' has no cells in the sheet.", exception!.Message);
        Assert.IsFalse(ws.Tables.Any());
    }

    [Test]
    [Issue("192")]
    public void Calculation_and_change_of_a_total_accept_equal_names()
    {
        using var wb = new XLWorkbook();
        var ws = CreateTableWithTotal(wb, XLTotalsRowFunction.Sum).Worksheet;
        ws.Cell("E9").FormulaA1 = "SUM(T[b])";
        ws.Cell("E10").FormulaA1 = "SUM(T[c])";
        var table = ws.Table("T");
        ws.Tables.Remove("T");
        ws.Cell("A1").Value = "b";
        ws.Tables.Add(table);

        ws.Cell("B4").Value = "total";

        // The reference stays at the column that had the name before.
        Assert.AreEqual((6, XLError.CellReference), ((double)ws.Cell("E9").Value, ws.Cell("E10").Value.GetError()));
        ws.Cell("B1").Value = "c";
        Assert.AreEqual("total", ws.Table("T").Field("c").TotalsRowLabel);
    }

    [Test]
    [Issue("192")]
    public void Sort_without_the_totals_row_keeps_the_totals_at_their_columns()
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotal(wb, XLTotalsRowFunction.Sum);

        table.Worksheet.Range("A1:B3").SortLeftToRight(XLSortOrder.Descending);

        CollectionAssert.AreEqual(new[] { ("b", XLTotalsRowFunction.Custom), ("a", XLTotalsRowFunction.None) }, table.Fields.Select(f => (f.Name, f.TotalsRowFunction)));
        Assert.AreEqual("SUBTOTAL(109,[a])", table.Field("b").TotalsRowFormulaA1);
    }

    [Test]
    [Issue("192")]
    public void Table_that_comes_back_keeps_the_function_of_its_total(
        [Values(XLTotalsRowFunction.Sum, XLTotalsRowFunction.Minimum, XLTotalsRowFunction.Maximum, XLTotalsRowFunction.Average, XLTotalsRowFunction.Count, XLTotalsRowFunction.CountNumbers, XLTotalsRowFunction.StandardDeviation, XLTotalsRowFunction.Variance)] XLTotalsRowFunction function)
    {
        using var wb = new XLWorkbook();
        var table = CreateTableWithTotal(wb, function);
        var ws = table.Worksheet;

        ws.Tables.Remove("T");
        ws.Tables.Add(table);

        Assert.AreEqual(function, table.Field("a").TotalsRowFunction);
    }

    private static IXLTable CreateTableWithTotal(XLWorkbook wb, XLTotalsRowFunction function)
    {
        // The area is A1:B4 with the totals row.
        var ws = wb.AddWorksheet();
        var table = ws.Cell("A1").InsertData(new object[] { ("a", "b"), (1, 2), (3, 4) }).CreateTable("T");
        table.ShowTotalsRow = true;
        table.Field("a").TotalsRowFunction = function;
        return table;
    }

    [Test]
    [Issue("192")]
    public void Column_that_left_the_table_does_not_come_back_with_its_id()
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb =>
        {
            // The table is in B1:C3 with the columns a and b.
            var ws = wb.Worksheet("S1");
            ws.Column(1).InsertColumnsBefore(1);
            ws.Cell("A1").Value = "aa";
            ws.Cell("D1").Value = "A1";

            // The new order of the columns is A1, a, b, and b leaves the table.
            ws.Range("B1:D3").SortLeftToRight();
            CollectionAssert.AreEqual(new[] { "a", "A1", "b" }, ws.Cells("B1:D1").Select(c => c.GetText()));
            ws.Cell("A1").Value = "a2";
            ws.Range("A1:C3").SortLeftToRight();
            CollectionAssert.AreEqual(new[] { "a", "A1", "a2" }, ws.Cells("A1:C1").Select(c => c.GetText()));
        });

        AssertTable(saved, "T", 7, ("A1", 10), ("a2", 11));
    }

    [Test]
    [Issue("192")]
    public void Sort_of_a_removed_table_moves_its_ids()
    {
        using var file = CreateWorkbookWithColumnFormats();

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            var table = ws.Table("T");
            ws.Tables.Remove("T");
            ws.Range("A1:B3").SortLeftToRight(XLSortOrder.Descending);
            ws.Tables.Add(table);
        });

        AssertTable(saved, "T", 7, ("b", 9), ("a", 5));
        AssertColumnFormats(saved);
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("192")]
    public void Table_that_comes_back_after_its_removal_keeps_ids(bool saveBetween)
    {
        using var file = CreateWorkbook(table =>
        {
            table.Comment = "note";
            table.DataFormatId = 1;
        });

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            var table = ws.Table("T");
            ws.Tables.Remove("T");
            if (saveBetween)
                wb.SaveAs(new MemoryStream());

            ws.Tables.Add(table);
            ws.Row(1).InsertRowsAbove(2);
            Assert.AreEqual("A3:B5", table.RangeAddress.ToString());
        });

        AssertTable(saved, "T", 7, ("a", 5), ("b", 9));
        using var document = SpreadsheetDocument.Open(saved, false);
        var savedTable = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!;
        Assert.NotNull(savedTable.DataFormatId);

        // The first save deletes the part with the comment, but the table keeps the comment.
        Assert.AreEqual("note", savedTable.Comment?.Value);
    }

    [Test]
    [Issue("192")]
    public void Removed_table_moves_with_its_cells()
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            var table = ws.Table("T");
            ws.Tables.Remove("T");
            ws.Row(1).InsertRowsAbove(2);
            ws.Tables.Add(table);
            Assert.AreEqual("A3:B5", table.RangeAddress.ToString());
            ws.Row(1).InsertRowsAbove(1);
            Assert.AreEqual("A4:B6", table.RangeAddress.ToString());
        });

        AssertTable(saved, "T", 7, ("a", 5), ("b", 9));
    }

    [Test]
    [Issue("192")]
    public void Only_one_of_two_removed_tables_at_the_same_address_can_come_back()
    {
        using var file = CreateWorkbook();
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet("S1");
        var first = ws.Table("T");
        ws.Tables.Remove("T");
        var second = ws.Range("A1:B3").CreateTable("Second");
        ws.Tables.Remove("Second");

        ws.Tables.Add(first);
        Assert.Throws<InvalidOperationException>(() => ws.Tables.Add(second));
        ws.Row(1).InsertRowsAbove(2);

        Assert.AreSame(first, ws.Tables.Single());
        Assert.AreEqual("A3:B5", first.RangeAddress.ToString());
    }

    [Test]
    [Issue("192")]
    public void New_table_at_the_address_of_a_moved_table_is_a_new_table()
    {
        using var file = CreateWorkbook(table => table.Comment = "note");

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            var table = ws.Table("T");
            table.ShowRowStripes = false;
            ws.Row(1).InsertRowsAbove(5);
            AddTable(ws, "New");
            Assert.AreNotSame(table, ws.Table("New"));
            ws.Tables.Remove("T");
            var second = ws.Range("A6:B8").CreateTable("Second");
            Assert.AreNotSame(table, second);
            Assert.True(second.ShowRowStripes);
        });

        using var document = SpreadsheetDocument.Open(saved, false);
        var tables = document.WorkbookPart!.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Select(p => p.Table!).ToList();
        CollectionAssert.AreEquivalent(new[] { 8, 9 }, tables.Select(t => t.Id!.Value));
        Assert.True(tables.All(t => t.Comment is null));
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

    [TestCase(false)]
    [TestCase(true)]
    [Issue("192")]
    public void Table_without_a_header_row_keeps_ids_after_a_change_of_its_columns(bool showHeaderRowAgain)
    {
        using var file = CreateWorkbook();

        using var inserted = LoadAndSave(file, wb => Change(wb.Worksheet("S1"), ws => ws.Column(2).InsertColumnsBefore(1)));
        using var deleted = LoadAndSave(file, wb => Change(wb.Worksheet("S1"), ws => ws.Column(1).Delete()));

        AssertTable(inserted, "T", 7, ("a", 5), ("Column2", 10), ("b", 9));
        AssertTable(deleted, "T", 7, ("b", 9));

        void Change(IXLWorksheet ws, Action<IXLWorksheet> changeColumns)
        {
            ws.Table("T").ShowHeaderRow = false;
            changeColumns(ws);
            ws.Table("T").ShowHeaderRow = showHeaderRowAgain;
        }
    }

    private static readonly (string Name, Action<IXLTable> Change, (string Name, uint Id)[] Columns)[] ColumnChanges =
    [
        ("delete of the first field", table => table.Field("a").Delete(), [("b", 9)]),
        ("delete of the last field", table => table.Field("b").Delete(), [("a", 5)]),
        ("delete of the first table column", table => DeleteTableColumn(table, 0), [("b", 9)]),
        ("delete of the last table column", table => DeleteTableColumn(table, 1), [("a", 5)]),
        ("new first columns", table => table.InsertColumnsBefore(2, true), [("Column1", 10), ("Column2", 11), ("a", 5), ("b", 9)]),
        ("new last column", table => table.InsertColumnsAfter(1, true), [("a", 5), ("b", 9), ("Column3", 10)]),
        ("new first column and delete of a field", table =>
        {
            table.InsertColumnsBefore(1, true);
            table.Field("a").Delete();
        }, [("Column1", 10), ("b", 9)]),
        ("delete of a table column and a new first column", table =>
        {
            DeleteTableColumn(table, 0);
            table.InsertColumnsBefore(1, true);
        }, [("Column1", 10), ("b", 9)]),
        ("delete of a new column", table =>
        {
            table.InsertColumnsBefore(1, true);
            table.Field(0).Delete();
        }, [("a", 5), ("b", 9)]),
        ("copy over a header cell after the change of the columns", table =>
        {
            table.Field("a").Delete();
            table.InsertColumnsBefore(1, true);
            table.ShowHeaderRow = true;
            var ws = table.Worksheet;
            ws.Cell("F1").Value = "copied";
            table.HeadersRow().LastCell().CopyFrom("F1");
        }, [("Column1", 10), ("copied", 9)])
    ];

    private static readonly TestCaseData[] ColumnChangeCases = ColumnChanges
        .SelectMany(change => new[] { "shown", "hidden", "hidden in the file" }.Select(headerRow =>
            new TestCaseData(change.Change, headerRow, change.Columns).SetArgDisplayNames(change.Name, "header row " + headerRow)))
        .ToArray();

    [TestCaseSource(nameof(ColumnChangeCases))]
    [Issue("192")]
    public void Columns_keep_ids_and_formats_after_a_change_of_the_columns(Action<IXLTable> change, string headerRow, (string Name, uint Id)[] columns)
    {
        using var file = CreateWorkbookWithColumnFormats();
        using var changedFile = headerRow == "hidden in the file"
            ? LoadAndSave(file, wb => wb.Worksheet("S1").Table("T").ShowHeaderRow = false)
            : file;

        using var saved = LoadAndSave(changedFile, wb =>
        {
            var table = wb.Worksheet("S1").Table("T");
            table.ShowHeaderRow = headerRow == "shown";
            change(table);
        });

        AssertTable(saved, "T", 7, columns);
        AssertColumnFormats(saved);
    }

    private static readonly TestCaseData[] ColumnSorts = new (string Name, Action<IXLWorksheet> Sort)[]
    {
        ("sort of the range of the table", ws => ws.Range("A1:B3").SortLeftToRight(XLSortOrder.Descending)),
        ("sort of the table", ws => ws.Table("T").SortLeftToRight(XLSortOrder.Descending)),
        ("sort of the header row", ws => ws.Row(1).SortLeftToRight(XLSortOrder.Descending)),
        ("sort before a copy over a header cell", ws =>
        {
            ws.Cell("F1").Value = "b";
            ws.Range("A1:B3").SortLeftToRight(XLSortOrder.Descending);
            ws.Cell("A1").CopyFrom("F1");
        }),
        ("sort of equal names", ws =>
        {
            // Two equal names are not valid. The writes after the sort correct the header row.
            ws.Cell("B1").CopyFrom("A1");
            ws.Range("A1:B3").SortLeftToRight(XLSortOrder.Descending);
            ws.Cell("A1").Value = "b";
        }),
        ("sort after an insert of a column", ws =>
        {
            ws.Column(1).InsertColumnsBefore(1);
            ws.Range("B1:C3").SortLeftToRight(XLSortOrder.Descending);
            ws.Column(1).Delete();
        }),
        ("sort after a change of the columns of the table", ws =>
        {
            ws.Column(2).InsertColumnsBefore(1);
            ws.Range("A1:C3").SortLeftToRight(XLSortOrder.Descending);

            // The sort puts the empty column last.
            ws.Column(3).Delete();
        }),
        ("sort of three columns", ws =>
        {
            // Each column gets a different place: b, aa, a. So the direction of the move is important.
            ws.Table("T").InsertColumnsAfter(1);
            ws.Cell("C1").Value = "aa";
            ws.Range("A1:C3").SortLeftToRight(XLSortOrder.Descending);
            ws.Table("T").Field("aa").Delete();
        })
    }.SelectMany(sort => new[] { false, true }.Select(readFields => new TestCaseData(sort.Sort, readFields)
        .SetArgDisplayNames(sort.Name, readFields ? "fields are read" : "fields are not read"))).ToArray();

    [TestCaseSource(nameof(ColumnSorts))]
    [Issue("192")]
    public void Columns_keep_ids_and_formats_after_a_sort_moved_them(Action<IXLWorksheet> sort, bool readFields)
    {
        using var file = CreateWorkbookWithColumnFormats();

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            if (readFields)
                Assert.AreEqual("a", ws.Table("T").Field(0).Name);

            sort(ws);
        });

        AssertTable(saved, "T", 7, ("b", 9), ("a", 5));
        AssertColumnFormats(saved);
    }

    [TestCase(false)]
    [TestCase(true)]
    [Issue("192")]
    public void Sort_moves_a_column_out_of_the_table(bool readFields)
    {
        using var file = CreateWorkbook();

        using var saved = LoadAndSave(file, wb =>
        {
            var ws = wb.Worksheet("S1");
            if (readFields)
                Assert.AreEqual("a", ws.Table("T").Field(0).Name);

            // The new order of the columns is c, b, a.
            ws.Cell("C1").Value = "c";
            ws.Range("A1:C3").SortLeftToRight(XLSortOrder.Descending);
        });

        AssertTable(saved, "T", 7, ("c", 10), ("b", 9));
    }

    [Test]
    [Issue("192")]
    public void Data_after_the_last_column_does_not_change_a_header_row()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("XFC1").InsertData(new object[] { ("a", "b"), (1, 2) });
        var table = ws.Range("XFC1:XFD2").CreateTable("T");

        var exception = Assert.Throws<ArgumentException>(() => ws.Cell("XFD1").InsertData(new object[] { ("c", "d") }));

        Assert.AreEqual("Data would write out of the sheet.", exception!.Message);
        CollectionAssert.AreEqual(new[] { "a", "b" }, table.Fields.Select(f => f.Name));
    }

    /// <summary>
    /// Create a workbook with a format for each column. The columns with the ids 5 and 9 have the font sizes 12 and 13.
    /// </summary>
    private static MemoryStream CreateWorkbookWithColumnFormats()
    {
        return CreateWorkbook(table =>
        {
            table.TableColumns!.Elements<TableColumn>().First().DataFormatId = 2;
            table.TableColumns.Elements<TableColumn>().Last().DataFormatId = 3;
        });
    }

    private static void AssertColumnFormats(Stream file)
    {
        using var document = SpreadsheetDocument.Open(file, false);
        var formats = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!.Elements<DifferentialFormat>().ToList();
        var savedColumns = document.WorkbookPart.WorksheetParts.SelectMany(p => p.TableDefinitionParts).Single().Table!.TableColumns!.Elements<TableColumn>();
        foreach (var column in savedColumns)
        {
            double? expectedSize = column.Id!.Value switch { 5 => 12, 9 => 13, _ => null };
            var format = column.DataFormatId is { } id ? formats[(int)id.Value] : null;
            Assert.AreEqual(expectedSize, format?.Font!.GetFirstChild<FontSize>()!.Val!.Value);
        }
    }

    private static void DeleteTableColumn(IXLTable table, int index)
    {
        // The method finds the field with the text of the first cell, also in a table without a header row.
        if (!table.ShowHeaderRow)
            table.DataRange.FirstRow().Cell(index + 1).Value = table.Field(index).Name;

        table.Column(index + 1).Delete();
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

            // The save deletes a cache without a slicer.
            var worksheetPart = workbookPart.WorksheetParts.Single(p => p.TableDefinitionParts.Any(t => t.Table!.Name == "T"));
            var slicersPart = worksheetPart.AddNewPart<SlicersPart>();
            slicersPart.Slicers = new X14.Slicers(new X14.Slicer { Name = "a", Cache = "Slicer_a", RowHeight = 241300 });
            worksheetPart.Worksheet!.AppendChild(new WorksheetExtensionList(
                new WorksheetExtension(new X14.SlicerList(new X14.SlicerRef { Id = worksheetPart.GetIdOfPart(slicersPart) })) { Uri = "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" }));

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
