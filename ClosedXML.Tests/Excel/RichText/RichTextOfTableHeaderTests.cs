using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.RichText;

/// <summary>
/// Tests of a rich text in the header row of a table.
/// </summary>
[TestFixture]
internal class RichTextOfTableHeaderTests
{
    private static readonly Dictionary<string, (Action<IXLRichText> Change, string Name)> Changes = new()
    {
        { "AddText", (r => r.AddText("x").SetBold(), "ax") },
        { "ClearText and AddText", (r => r.ClearText().AddText("x").SetBold(), "x") },
        { "Text of a string", (r => r.SetBold().First().Text = "new", "new") },
        { "Text of a part", (r => r.SetBold().Substring(0, 1).First().Text = "part", "part") },
        { "CopyFrom", (r =>
            {
                using var wb = new XLWorkbook();
                var source = wb.AddWorksheet().Cell("A1").CreateRichText();
                source.AddText("source").SetBold();
                r.CopyFrom(source);
            }, "source")
        },
        { "Quote", (r => r.ClearText().AddText("'b").SetBold(), "'b") },
        { "Case", (r => r.ClearText().AddText("A").SetBold(), "A") },
        { "Format", (r => r.SetBold(), "a") },
        { "Two strings", (r => r.ClearText().AddText("c").SetBold().AddText("d"), "cd") },
    };

    private static IEnumerable<string> ChangeNames => Changes.Keys;

    [Test]
    [Issue("271")]
    public void Rich_text_of_a_header_cell_renames_the_field(
        [ValueSource(nameof(ChangeNames))] string change, [Values] bool readFields, [Values] bool create, [Values] bool isFormula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        if (isFormula)
            ws.Cell("K1").FormulaA1 = "\"a\"";

        if (readFields)
            _ = table.Field(0).Name;

        var name = Changes[change].Name;
        ws.Cell("A1").FormulaA1 = $"SUM(Data[{name.Replace("'", "''")}])";
        ws.Cell("A2").FormulaA1 = "SUM(Data[b])";
        wb.RecalculateAllFormulas();

        Changes[change].Change(create ? ws.Cell("K1").CreateRichText() : ws.Cell("K1").GetRichText());

        AssertNames(ws, name, "b");
        Assert.IsTrue(ws.Cell("K1").GetRichText().Any(s => s.Bold));
        Assert.AreEqual(1, ws.Cell("A1").Value);
        Assert.AreEqual(10, ws.Cell("A2").Value);

        // The second save uses the result of the first one.
        for (var i = 0; i < 2; ++i)
        {
            using var loaded = SaveAndLoad(wb, name, "b");
            Assert.IsTrue(loaded.Worksheet(1).Cell("K1").GetRichText().Any(s => s.Bold));
            loaded.RecalculateAllFormulas();
            Assert.AreEqual(1, loaded.Worksheet(1).Cell("A1").Value);
        }
    }

    [Test]
    [Issue("271")]
    public void Name_of_a_different_field_does_not_change_the_cell(
        [Values("AddText", "Text")] string change, [Values("b", "B")] string name, [Values] bool readFields)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        if (readFields)
            _ = table.Field(0).Name;

        var cell = ws.Cell("K1");
        var richText = cell.GetRichText();
        if (change == "AddText")
        {
            richText.ClearText();
            Assert.Throws<ArgumentException>(() => richText.AddText(name));
            Assert.AreEqual(string.Empty, cell.Value);
            Assert.AreEqual(0, richText.Count);
        }
        else
        {
            Assert.Throws<ArgumentException>(() => richText.First().Text = name);
            Assert.AreEqual("a", cell.Value);
            Assert.AreEqual("a", richText.Text);
            Assert.AreEqual("a", table.Field(0).Name);
        }

        // The object can still change the cell.
        richText.AddText("c");
        AssertNames(ws, change == "AddText" ? "c" : "ac", "b");
        using var loaded = SaveAndLoad(wb, change == "AddText" ? "c" : "ac", "b");
    }

    [Test]
    [Issue("271")]
    public void Name_of_a_different_field_keeps_the_formula([Values] bool readFields)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        var cell = ws.Cell("K1");
        if (readFields)
        {
            _ = table.Field(0).Name;
            cell.FormulaA1 = "\"b\"";
            Assert.Throws<ArgumentException>(() => cell.CreateRichText());
            Assert.Throws<ArgumentException>(() => cell.GetRichText().SetBold());
            Assert.AreEqual("a", table.Field(0).Name);
        }

        cell.FormulaA1 = "1+1";
        var richText = cell.GetRichText();
        Assert.Throws<ArgumentException>(() => richText.First().Text = "b");

        Assert.IsTrue(cell.HasFormula);
        richText.AddText("x");
        AssertNames(ws, richText.Text, "b");
    }

    [Test]
    [Issue("271")]
    public void Empty_rich_text_gets_a_name_only_in_the_save([Values] bool readFields, [Values] bool hasTotals)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        if (hasTotals)
        {
            table.ShowTotalsRow = true;
            table.Field(0).TotalsRowFunction = XLTotalsRowFunction.Sum;
        }

        var richText = ws.Cell("K1").GetRichText();
        richText.SetBold();
        richText.ClearText();
        ws.Cell("A1").FormulaA1 = "SUM(Data[Column1])";
        if (readFields)
        {
            Assert.AreEqual("Column1", table.Field(0).Name);
            _ = table.HeadersRow();
        }

        // These operations read the fields, and they must not make the object old.
        Assert.AreEqual(1, ws.Cell("A1").Value);
        ws.Cell("L1").Value = "other";
        Assert.AreEqual(string.Empty, ws.Cell("K1").Value);
        if (hasTotals)
            Assert.AreEqual(1, table.Field(0).TotalsCell.Value);

        using (SaveAndLoad(wb, "Column1", "other"))
        {
            Assert.AreEqual("Column1", ws.Cell("K1").Value);
        }

        // The save changed the cell, so the object is old.
        Assert.Throws<InvalidOperationException>(() => richText.AddText("x"));
        ws.Cell("K1").GetRichText().ClearText().AddText("x").SetBold();
        using var loaded = SaveAndLoad(wb, "x", "other");
        Assert.IsTrue(loaded.Worksheet(1).Cell("K1").GetRichText().First().Bold);
        if (hasTotals)
            Assert.AreEqual(XLTotalsRowFunction.Sum, loaded.Worksheet(1).Table(0).Field("x").TotalsRowFunction);
    }

    [Test]
    [Issue("271")]
    public void Header_cells_can_swap_their_texts()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("K1").InsertTable(new[] { new { Column1 = 1, Column2 = 10 } }, "Data");
        var first = ws.Cell("K1").GetRichText();
        var second = ws.Cell("L1").GetRichText();

        first.ClearText();
        second.ClearText();
        first.AddText("Column2").SetBold();
        second.AddText("Column1").SetItalic();

        AssertNames(ws, "Column2", "Column1");
        using var loaded = SaveAndLoad(wb, "Column2", "Column1");
        Assert.IsTrue(loaded.Worksheet(1).Cell("K1").GetRichText().First().Bold);
        Assert.IsTrue(loaded.Worksheet(1).Cell("L1").GetRichText().First().Italic);
    }

    [Test]
    [Issue("271")]
    public void New_name_keeps_the_total_of_the_field([Values] bool insertColumn)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        table.ShowTotalsRow = true;
        table.Field("b").TotalsRowFunction = XLTotalsRowFunction.Sum;
        if (insertColumn)
        {
            // The names of the fields are not current after the insert.
            ws.Column("L").InsertColumnsBefore(1);
            ws.Cell("L1").Value = "c";
        }

        var header = ws.Cell(insertColumn ? "M1" : "L1");
        header.GetRichText().AddText("x").SetBold();

        var field = table.Field("bx");
        Assert.AreEqual(XLTotalsRowFunction.Sum, field.TotalsRowFunction);
        Assert.AreEqual("SUBTOTAL(109,[bx])", field.TotalsRowFormulaA1);
        Assert.AreEqual(10, field.TotalsCell.Value);
        Assert.IsTrue(header.GetRichText().Last().Bold);
    }

    [Test]
    [Issue("271")]
    public void New_name_keeps_the_formula_of_a_different_header_cell([Values] bool readFields)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        if (readFields)
            _ = table.Field(0).Name;

        ws.Cell("L1").FormulaA1 = "1+1";
        Assert.AreEqual(2, ws.Cell("L1").Value);

        ws.Cell("K1").GetRichText().AddText("x").SetBold();

        Assert.IsTrue(ws.Cell("L1").HasFormula);
        Assert.AreEqual("ax", table.Field(0).Name);
    }

    [Test]
    [Issue("271")]
    public void Rich_text_can_correct_equal_header_texts()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("K1").Value = "a";
        ws.Cell("L1").Value = "a";
        ws.Cell("K2").Value = 1;
        ws.Cell("L2").Value = 2;
        ws.Range("K1:L2").CreateTable("Data");

        // A format is not a new name.
        ws.Cell("K1").GetRichText().SetBold();
        ws.Cell("L1").GetRichText().AddText("x").SetBold();

        AssertNames(ws, "a", "ax");
        using var loaded = SaveAndLoad(wb, "a", "ax");
    }

    [Test]
    [Issue("271")]
    public void Copy_of_an_empty_rich_text_gets_a_name_in_the_save()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        CreateTable(ws);
        ws.Cell("A1").CreateRichText();

        ws.Cell("A1").CopyTo("K1");

        AssertFields(ws, "Column1", "b");
        using var loaded = SaveAndLoad(wb, "Column1", "b");
    }

    [Test]
    [Issue("271")]
    public void Too_long_text_does_not_rename_the_field()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var table = CreateTable(ws);
        var richText = ws.Cell("K1").GetRichText();

        Assert.Throws<ArgumentOutOfRangeException>(() => richText.AddText(new string('b', 32767)));

        Assert.AreEqual("a", table.Field(0).Name);
        AssertNames(ws, "a", "b");
    }

    private static IXLTable CreateTable(IXLWorksheet ws)
    {
        return ws.Cell("K1").InsertTable(new[] { new { a = 1, b = 10 } }, "Data");
    }

    private static void AssertNames(IXLWorksheet ws, params string[] names)
    {
        AssertFields(ws, names);
        Assert.AreEqual(names, ws.Table("Data").HeadersRow().Cells().Select(cell => cell.GetText()));
    }

    private static void AssertFields(IXLWorksheet ws, params string[] names)
    {
        var fields = ws.Table("Data").Fields.ToList();
        Assert.AreEqual(names, fields.Select(field => field.Name));
        for (var i = 0; i < names.Length; ++i)
            Assert.AreSame(fields[i], ws.Table("Data").Field(names[i]));
    }

    private static XLWorkbook SaveAndLoad(XLWorkbook wb, params string[] names)
    {
        var stream = new MemoryStream();
        wb.SaveAs(stream);

        // The load can correct a table part, so look at the part. Excel repairs a file with different names.
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var columns = PackageEditor.Read(stream, "xl/tables/table1.xml").Descendants(ns + "tableColumn").Select(column => (string)column.Attribute("name"));
        Assert.AreEqual(names, columns);
        var loaded = new XLWorkbook(stream);
        AssertNames(loaded.Worksheet(1), names);
        return loaded;
    }
}
