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

    [TestCase(true, false, "<f ca=\"1\">RAND()</f>")]
    [TestCase(true, true, "<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>")]
    [TestCase(false, false, "<f>RAND()</f>")]
    [TestCase(false, false, "<f ca=\"1\">RAND()</f>")]
    [TestCase(false, false, "<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>")]
    [TestCase(false, true, "<f t=\"array\" aca=\"1\" ref=\"B2:B2\" ca=\"1\">RAND()</f>")]
    public void New_table_row_gets_attributes_of_row_above(bool propagateExtraColumns, bool isDynamic, string formula)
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

    [Test]
    public void New_table_row_does_not_get_attributes_of_different_formula()
    {
        using var file = CreateFile(ws =>
        {
            ws.Cell("A1").InsertTable(new[] { new { Number = 1, Random = 0 }, new { Number = 2, Random = 0 } });
            ws.Cell("B2").FormulaA1 = "RAND()";
            ws.Cell("B3").FormulaA1 = "RAND()";
        }, "<f>RAND()</f>", "<f ca=\"1\">RAND()+1</f>");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Tables.Single().AppendData(new[] { new { Number = 3 } });

        AssertSavedFormulas(wb, "<f>RAND()</f>", "<f ca=\"1\">RAND()+1</f>", "<f>RAND()</f>");
    }

    [Test]
    public void Rename_of_table_keeps_attributes_of_total()
    {
        using var file = CreateFile(ws =>
        {
            var table = ws.Cell("A1").InsertTable(new[] { new { Number = 1 } }, "Old").SetShowTotalsRow();
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
        }, "<f ca=\"1\">SUBTOTAL(109,Old[Number])</f>");
        using var wb = new XLWorkbook(file);

        wb.Worksheet(1).Tables.Single().Name = "New";

        AssertSavedFormulas(wb, "<f ca=\"1\">SUBTOTAL(109,New[Number])</f>");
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
    private static MemoryStream CreateFile(Action<IXLWorksheet> fill, params string[] contents)
    {
        using var wb = new XLWorkbook();
        fill(wb.AddWorksheet());
        var index = 0;
        var file = PackageEditor.Edit(PackageEditor.Save(wb), SheetPart, xml => Regex.Replace(
            xml,
            "<x:f.*?</x:f>(<x:v>.*?</x:v>)?",
            _ => Regex.Replace(contents[index++], "<(/?)([fv])", "<$1x:$2")));
        Assert.AreEqual(contents.Length, index);
        return file;
    }

    private static void AssertSavedFormulas(XLWorkbook wb, params string[] formulas)
    {
        using var saved = PackageEditor.Save(wb);
        CollectionAssert.AreEqual(formulas, PackageEditor.ReadElements(saved, SheetPart, "f").ToArray());
    }
}
