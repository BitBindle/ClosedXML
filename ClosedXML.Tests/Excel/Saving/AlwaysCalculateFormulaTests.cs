using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.Saving;

/// <summary>
/// Tests of the attributes <c>ca</c> and <c>aca</c> of a formula (ISO/IEC 29500-1, 18.3.1.40). Excel writes them for a formula with
/// a volatile function.
/// </summary>
[TestFixture]
public class AlwaysCalculateFormulaTests
{
    private const string SheetPart = "xl/worksheets/sheet1.xml";
    private const string SecondSheetPart = "xl/worksheets/sheet2.xml";

    [TestCase("<f ca=\"1\">RAND()</f>")]
    [TestCase("<f t=\"array\" ref=\"A1:A1\" ca=\"1\">RAND()</f>")]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"A1:A1\">RAND()</f>")]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">RAND()</f>")]
    [TestCase("<f>RAND()</f>")]
    [TestCase("<f t=\"array\" ref=\"A1:A1\">RAND()</f>")]
    public void Save_keeps_attributes_of_loaded_formula(string formula)
    {
        using var file = CreateFile(ws => ws.Cell("A1").FormulaA1 = "RAND()", formula);
        using var wb = new XLWorkbook(file);

        AssertSavedFormulas(wb, formula);
    }

    [Test]
    public void Save_keeps_attributes_of_dynamic_array_formula()
    {
        const string formula = "<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">_xlfn.RANDARRAY(1)</f>";
        using var file = CreateFile(ws => ws.Cell("A1").SetDynamicFormulaA1("RANDARRAY(1)"), formula);
        using var wb = new XLWorkbook(file);

        AssertSavedFormulas(wb, formula);
    }

    [Test]
    public void Each_cell_of_shared_formula_has_its_attribute()
    {
        using var file = CreateFile(
            ws => ws.Cells("A1:A3").FormulaA1 = "RAND()",
            "<f t=\"shared\" ref=\"A1:A3\" ca=\"1\" si=\"0\">RAND()</f>",
            "<f t=\"shared\" ca=\"1\" si=\"0\"/>",
            "<f t=\"shared\" si=\"0\"/>");
        using var wb = new XLWorkbook(file);

        AssertSavedFormulas(wb, "<f ca=\"1\">RAND()</f>", "<f ca=\"1\">RAND()</f>", "<f>RAND()</f>");
    }

    [Test]
    public void Attribute_does_not_change_the_loaded_value()
    {
        using var file = CreateFile(ws => ws.Cell("A1").FormulaA1 = "RAND()", "<f ca=\"1\">RAND()</f><v>5</v>");
        using var wb = new XLWorkbook(file);

        Assert.AreEqual(5, wb.Worksheet(1).Cell("A1").Value);
    }

    [TestCase("<f ca=\"1\">RAND()+D5</f>", "<f ca=\"1\">RAND()+D6</f>")]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">RAND()+D5</f>", "<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">RAND()+D6</f>")]
    public void Shift_of_references_keeps_attributes(string formula, string shiftedFormula)
    {
        using var file = CreateFile(ws => ws.Cell("A1").FormulaA1 = "RAND()+D5", formula);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Row(3).InsertRowsAbove(1);

        AssertSavedFormulas(wb, shiftedFormula);
    }

    [Test]
    public void Shift_of_references_keeps_attributes_of_dynamic_array_formula()
    {
        using var file = CreateFile(
            ws => ws.Cell("A1").SetDynamicFormulaA1("RAND()+D5"),
            "<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">RAND()+D5</f>");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Row(3).InsertRowsAbove(1);

        AssertSavedFormulas(wb, "<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">RAND()+D6</f>");
    }

    [Test]
    public void Copy_of_cell_keeps_attributes(
        [Values("<f ca=\"1\">RAND()</f>", "<f>RAND()</f>", "<f t=\"array\" aca=\"1\" ref=\"A1:A1\" ca=\"1\">RAND()</f>")] string formula,
        [Values] bool isDynamic)
    {
        using var file = CreateFile(ws => SetFormula(ws.Cell("A1"), "RAND()", isDynamic), formula);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);

        ws.Cell("B1").CopyFrom(ws.Cell("A1"));

        AssertSavedFormulas(wb, formula, formula.Replace("A1", "B1"));
    }

    [Test]
    public void Totals_row_keeps_attributes_when_the_table_hides_it(
        [Values("<f ca=\"1\">RAND()</f>", "<f t=\"array\" aca=\"1\" ref=\"A3:A3\" ca=\"1\">RAND()</f>")] string formula,
        [Values] bool isDynamic)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").InsertTable(new[] { new { Number = 1 } }).SetShowTotalsRow();
            SetFormula(ws.Cell("A3"), "RAND()", isDynamic);
        }, formula);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Tables.Single().SetShowTotalsRow(false).SetShowTotalsRow();

        AssertSavedFormulas(wb, formula);
    }

    [TestCase("<f>RAND()</f>", false, false)]
    [TestCase("<f>RAND()</f>", false, true)]
    [TestCase("<f ca=\"1\">RAND()</f>", false, false)]
    [TestCase("<f ca=\"1\">RAND()</f>", false, true)]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>", false, false)]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>", false, true)]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>", true, false)]
    [TestCase("<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>", true, true)]
    public void New_table_row_gets_attributes_of_row_above(string formula, bool isDynamic, bool propagateExtraColumns)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").InsertTable(new[] { new { Number = 1, Random = 0 } });

            // The table part has a mark for an array formula of the column.
            if (!isDynamic && formula.Contains("array"))
                ws.Range("B2:B2").FormulaArrayA1 = "RAND()";
            else
                SetFormula(ws.Cell("B2"), "RAND()", isDynamic);
        }, formula);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Tables.Single().AppendData(new[] { new { Number = 2 } }, propagateExtraColumns);

        AssertSavedFormulas(wb, formula, formula.Replace("B2", "B3"));
    }

    [TestCase("<f>RAND()</f>", "<f ca=\"1\">RAND()+1</f>")]
    [TestCase("<f ca=\"1\">RAND()</f>", "<f>RAND()+1</f>")]
    public void New_table_row_gets_attributes_of_nearest_row_with_formula_of_column(string columnFormula, string differentFormula)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").InsertTable(new[] { new { Number = 1, Random = 0 }, new { Number = 2, Random = 0 } });
            ws.Cell("B2").FormulaA1 = "RAND()";
            ws.Cell("B3").FormulaA1 = "RAND()";
        }, columnFormula, differentFormula);
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Tables.Single().AppendData(new[] { new { Number = 3 } });

        AssertSavedFormulas(wb, columnFormula, differentFormula, columnFormula);
    }

    [Test]
    public void Total_with_function_keeps_attributes_when_its_cell_changes(
        [Values("<f ca=\"1\">SUBTOTAL(109,Old[First Number])</f>", "<f t=\"array\" aca=\"1\" ref=\"A3:A3\" ca=\"1\">SUBTOTAL(109,Old[First Number])</f>")] string formula,
        [Values] bool isDynamic,
        [Values("hide and show", "resize", "rename of hidden column", "copy with hidden totals row")] string change)
    {
        using var file = CreateFile(ws => AddTableWithTotal(ws, isDynamic), formula);
        using var wb = new XLWorkbook(file);
        var ws = wb.Worksheet(1);
        var table = ws.Tables.Single();
        var sheetPart = SheetPart;

        switch (change)
        {
            case "hide and show":
                table.SetShowTotalsRow(false).SetShowTotalsRow();
                break;
            case "resize":
                table.Resize("A1:A5");
                formula = formula.Replace("A3", "A5");
                break;
            case "rename of hidden column":
                table.SetShowTotalsRow(false);
                table.Field(0).Name = "Second Number";
                table.SetShowTotalsRow();
                formula = formula.Replace("First", "Second");
                break;
            default:
                table.SetShowTotalsRow(false);
                var copy = ws.CopyTo("Copy").Tables.Single().SetShowTotalsRow();
                formula = formula.Replace("Old", copy.Name);
                sheetPart = SecondSheetPart;
                break;
        }

        AssertSavedFormulas(wb, [formula], sheetPart);
    }

    /// <summary>
    /// The total has the name of the table only if the name of the column has a space.
    /// </summary>
    [Test]
    public void Rename_of_table_keeps_attributes_of_total(
        [Values("<f ca=\"1\">SUBTOTAL(109,Old[First Number])</f>", "<f t=\"array\" aca=\"1\" ref=\"A3:A3\" ca=\"1\">SUBTOTAL(109,Old[First Number])</f>")] string formula,
        [Values] bool isDynamic,
        [Values] bool isRemoved)
    {
        using var file = CreateFile(ws => AddTableWithTotal(ws, isDynamic), formula);
        using var wb = new XLWorkbook(file);
        var tables = wb.Worksheet(1).Tables;
        var table = tables.Single();
        if (isRemoved)
            tables.Remove("Old");

        table.Name = "New";

        if (isRemoved)
            tables.Add(table);

        AssertSavedFormulas(wb, formula.Replace("Old", "New"));
    }

    /// <summary>
    /// Only a file can have two tables with the same name. The name means the table of the first sheet.
    /// </summary>
    [Test]
    public void Rename_of_second_table_with_same_name_keeps_attributes_of_total(
        [Values("<f ca=\"1\">SUBTOTAL(109,Old[First Number])</f>", "<f t=\"array\" aca=\"1\" ref=\"A3:A3\" ca=\"1\">SUBTOTAL(109,Old[First Number])</f>")] string formula,
        [Values] bool isDynamic)
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").InsertTable(new[] { new { Number = 1 } }, "Other");
            AddTableWithTotal(ws.Workbook.AddWorksheet("Second"), isDynamic);
        }, [formula], SecondSheetPart);
        PackageEditor.Edit(file, "xl/tables/table1.xml", xml => xml.Replace("\"Other\"", "\"Old\""));
        using var wb = new XLWorkbook(file);
        Assert.AreEqual("Old", wb.Worksheet(1).Tables.Single().Name);

        wb.Worksheet("Second").Tables.Single().Name = "New";

        AssertSavedFormulas(wb, [formula.Replace("Old", "New")], SecondSheetPart);
    }

    [Test]
    public void New_function_of_total_does_not_get_attributes_of_removed_function([Values] bool setWhileHidden)
    {
        using var file = CreateFile(ws => AddTableWithTotal(ws, isDynamic: false), "<f ca=\"1\">SUBTOTAL(109,Old[First Number])</f>");
        using var wb = new XLWorkbook(file);
        var table = wb.Worksheet(1).Tables.Single();
        table.SetShowTotalsRow(false);
        table.Field(0).TotalsRowFunction = XLTotalsRowFunction.None;

        if (!setWhileHidden)
            table.SetShowTotalsRow();

        table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
        table.SetShowTotalsRow();

        AssertSavedFormulas(wb, "<f>SUBTOTAL(109,Old[First Number])</f>");
    }

    [Test]
    public void Different_function_of_total_removes_attributes()
    {
        using var file = CreateFile(ws =>
        {
            var table = ws.Cell("A1").InsertTable(new[] { new { Number = 1 } }).SetShowTotalsRow();
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
        }, "<f ca=\"1\">SUBTOTAL(109,[Number])</f>");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Tables.Single().Field(0).TotalsRowFunction = XLTotalsRowFunction.Count;

        AssertSavedFormulas(wb, "<f>SUBTOTAL(103,Table1[Number])</f>");
    }

    [Test]
    public void New_formula_does_not_have_attribute_of_replaced_formula()
    {
        using var file = CreateFile(ws => ws.Cell("A1").FormulaA1 = "RAND()", "<f ca=\"1\">RAND()</f>");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Cell("A1").FormulaA1 = "1+2";

        AssertSavedFormulas(wb, "<f>1+2</f>");
    }

    private static void AddTableWithTotal(IXLWorksheet ws, bool isDynamic)
    {
        ws.Cell("A1").Value = "First Number";
        ws.Cell("A2").Value = 1;
        var table = ws.Range("A1:A2").CreateTable("Old").SetShowTotalsRow();
        table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
        SetFormula(ws.Cell("A3"), "SUBTOTAL(109,Old[First Number])", isDynamic);
    }

    private static void SetFormula(IXLCell cell, string formula, bool isDynamic)
    {
        // A dynamic array formula has a flag in the metadata of its cell.
        if (isDynamic)
            cell.SetDynamicFormulaA1(formula);
        else
            cell.FormulaA1 = formula;
    }

    /// <summary>
    /// Create a file and replace the content of each cell with a formula, in the order of the cells.
    /// </summary>
    private static MemoryStream CreateFile(Action<IXLWorksheet> fill, params string[] contents) => CreateFile(fill, contents, SheetPart);

    private static MemoryStream CreateFile(Action<IXLWorksheet> fill, string[] contents, string sheetPart)
    {
        using var wb = new XLWorkbook();
        fill(wb.AddWorksheet());
        var index = 0;
        var file = PackageEditor.Edit(PackageEditor.Save(wb), sheetPart, xml => Regex.Replace(
            xml,
            "<x:f.*?</x:f>(<x:v>.*?</x:v>)?",
            _ => Regex.Replace(contents[index++], "<(/?)([fv])", "<$1x:$2")));
        Assert.AreEqual(contents.Length, index);
        return file;
    }

    private static void AssertSavedFormulas(XLWorkbook wb, params string[] formulas) => AssertSavedFormulas(wb, formulas, SheetPart);

    private static void AssertSavedFormulas(XLWorkbook wb, string[] formulas, string sheetPart)
    {
        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(formulas, PackageEditor.ReadElements(saved, sheetPart, "f"));
    }
}
