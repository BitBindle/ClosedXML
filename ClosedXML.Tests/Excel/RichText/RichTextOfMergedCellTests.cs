using System;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.RichText;

/// <summary>
/// Tests of the rich text of merged cells.
/// </summary>
[TestFixture]
internal class RichTextOfMergedCellTests
{
    [Test]
    [Issue("272")]
    public void Rich_text_does_not_change_a_merged_cell_that_is_not_the_first([Values] bool create)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").Merge();
        var cell = ws.Cell("B1");

        var richText = create ? cell.CreateRichText() : cell.GetRichText();
        Assert.IsTrue(cell.Value.IsBlank);
        richText.AddText("rich").SetBold();
        richText.Phonetics.Add("ph", 0, 1).SetBold();
        richText.Substring(0, 1).SetItalic();
        richText.First().Text = "new";
        richText.Phonetics.ClearText();
        richText.ClearFont().ClearText().AddText("rich");

        Assert.AreEqual("rich", richText.Text);
        Assert.IsTrue(cell.Value.IsBlank);
        Assert.IsFalse(cell.HasRichText);
        Assert.IsTrue(cell.IsEmpty(XLCellsUsedOptions.Contents));

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        Assert.IsTrue(loaded.Worksheet(1).Cell("B1").Value.IsBlank);
    }

    [Test]
    [Issue("272")]
    public void Merged_cell_refuses_a_content_that_is_not_valid()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").Merge();
        var richText = ws.Cell("B1").GetRichText();

        Assert.Throws<ArgumentOutOfRangeException>(() => richText.AddText(new string('a', 32768)));
        Assert.Throws<ArgumentException>(() => richText.Phonetics.Add("ph", 0, 1));

        Assert.AreEqual(0, richText.Length);
        Assert.AreEqual(0, richText.Phonetics.Count);
    }

    [Test]
    [Issue("272")]
    public void Rich_text_changes_the_first_merged_cell()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").Merge();

        ws.Cell("A1").CreateRichText().AddText("rich").SetBold();

        Assert.AreEqual("rich", ws.Cell("A1").Value);
        Assert.IsTrue(ws.Cell("A1").HasRichText);
    }

    [Test]
    [Issue("272")]
    public void Object_from_before_the_merge_does_not_change_the_cell([Values("value", "formula", "rich text")] string kind)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var cell = ws.Cell("B1");
        if (kind == "formula")
            cell.FormulaA1 = "1+1";
        else
            cell.Value = "text";

        var richText = cell.GetRichText();
        if (kind == "rich text")
            richText.SetBold();

        ws.Range("A1:B1").Merge();
        var value = cell.Value;
        var formula = cell.FormulaA1;
        Assert.DoesNotThrow(() => richText.AddText("more").SetItalic());

        Assert.AreEqual(value, cell.Value);
        Assert.AreEqual(formula, cell.FormulaA1);

        // The cell does not have the old content of the object, so a later change must not replace the content of the cell.
        ws.Range("A1:B1").Unmerge();
        Assert.Throws<InvalidOperationException>(() => richText.AddText("x"));
        Assert.AreEqual(value, cell.Value);
    }

    [Test]
    [Issue("272")]
    public void Rich_text_does_not_change_a_merged_cell_that_a_file_has_a_text_for()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Range("A1:B1").Merge();

        // Only a file can have such a cell.
        ws.Internals.CellsCollection.ValueSlice.SetCellValue(new Point(1, 2), "hidden");
        var cell = ws.Cell("B1");

        var richText = cell.GetRichText();
        Assert.AreEqual("hidden", richText.Text);
        richText.AddText("more");
        cell.CreateRichText().SetBold();

        Assert.AreEqual("hidden", cell.Value);
        Assert.IsFalse(cell.HasRichText);
    }

    [Test]
    [Issue("272")]
    public void Rich_text_of_a_merged_cell_in_an_array_formula_does_not_throw()
    {
        using var wb = new XLWorkbook();
        var ws = (XLWorksheet)wb.AddWorksheet();
        ws.Range("A2:B2").Merge();
        var area = Area.Parse("B1:B3");
        foreach (var point in area)
            ws.Internals.CellsCollection.ValueSlice.SetCellValue(point, 2);

        ws.Cell("B1").Formula = XLCellFormula.DataTable1D(area, new Point(9, 9), false, true);

        ws.Cell("B2").Value = "value";
        ws.Cell("B2").CreateRichText().AddText("rich");
        ws.Cell("B2").GetRichText().AddText("rich");

        Assert.AreEqual(2, ws.Cell("B2").CachedValue);
        Assert.IsNotNull(ws.Cell("B1").Formula);
    }

    [Test]
    [Issue("272")]
    public void Comment_of_a_merged_cell_keeps_its_changes([Values("A1", "B1")] string address)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").Merge();
        var comment = ws.Cell(address).CreateComment();

        comment.AddText("text").SetBold();
        comment.Substring(0, 2).SetItalic();

        using var stream = new MemoryStream();
        wb.SaveAs(stream);
        using var loaded = new XLWorkbook(stream);
        var strings = loaded.Worksheet(1).Cell(address).GetComment().ToList();
        Assert.AreEqual("te:True:True|xt:True:False", string.Join("|", strings.Select(s => $"{s.Text}:{s.Bold}:{s.Italic}")));
    }
}
