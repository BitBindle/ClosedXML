using ClosedXML.Excel;
using NUnit.Framework;
using System.Drawing;
using System.Linq;

namespace ClosedXML.Tests;

[TestFixture]
public class CopyingRangesTests
{
    [Test]
    public void CopyingColumns()
    {
        var wb = new XLWorkbook();
        IXLWorksheet ws = wb.Worksheets.Add("Sheet");

        IXLColumn column1 = ws.Column(1);
        column1.Cell(1).Style.Fill.SetBackgroundColor(XLColor.Red);
        column1.Cell(2).Style.Fill.SetBackgroundColor(XLColor.FromArgb(1, 1, 1));
        column1.Cell(3).Style.Fill.SetBackgroundColor(XLColor.FromHtml("#CCCCCC"));
        column1.Cell(4).Style.Fill.SetBackgroundColor(XLColor.FromIndex(26));
        column1.Cell(5).Style.Fill.SetBackgroundColor(XLColor.FromColor(Color.MediumSeaGreen));
        column1.Cell(6).Style.Fill.SetBackgroundColor(XLColor.FromName("Blue"));
        column1.Cell(7).Style.Fill.SetBackgroundColor(XLColor.FromTheme(XLThemeColor.Accent3));

        ws.Cell(1, 2).CopyFrom(column1);
        ws.Cell(1, 3).CopyFrom(column1.Column(1, 7));

        IXLColumn column2 = ws.Column(2);
        Assert.AreEqual(XLColor.Red, column2.Cell(1).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromArgb(1, 1, 1), column2.Cell(2).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromHtml("#CCCCCC"), column2.Cell(3).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromIndex(26), column2.Cell(4).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromColor(Color.MediumSeaGreen),
            column2.Cell(5).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromName("Blue"), column2.Cell(6).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent3), column2.Cell(7).Style.Fill.BackgroundColor);

        IXLColumn column3 = ws.Column(3);
        Assert.AreEqual(XLColor.Red, column3.Cell(1).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromArgb(1, 1, 1), column3.Cell(2).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromHtml("#CCCCCC"), column3.Cell(3).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromIndex(26), column3.Cell(4).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromColor(Color.MediumSeaGreen),
            column3.Cell(5).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromName("Blue"), column3.Cell(6).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent3), column3.Cell(7).Style.Fill.BackgroundColor);
    }

    [Test]
    public void CopyingRows()
    {
        var wb = new XLWorkbook();
        IXLWorksheet ws = wb.Worksheets.Add("Sheet");

        IXLRow row1 = ws.Row(1);
        FillRow(row1);

        ws.Cell(2, 1).CopyFrom(row1);
        ws.Cell(3, 1).CopyFrom(row1.Row(1, 7));

        IXLRow row2 = ws.Row(2);
        Assert.AreEqual(XLColor.Red, row2.Cell(1).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromArgb(1, 1, 1), row2.Cell(2).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromHtml("#CCCCCC"), row2.Cell(3).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromIndex(26), row2.Cell(4).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromColor(Color.MediumSeaGreen), row2.Cell(5).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromName("Blue"), row2.Cell(6).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent3), row2.Cell(7).Style.Fill.BackgroundColor);

        IXLRow row3 = ws.Row(3);
        Assert.AreEqual(XLColor.Red, row3.Cell(1).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromArgb(1, 1, 1), row3.Cell(2).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromHtml("#CCCCCC"), row3.Cell(3).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromIndex(26), row3.Cell(4).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromColor(Color.MediumSeaGreen), row3.Cell(5).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromName("Blue"), row3.Cell(6).Style.Fill.BackgroundColor);
        Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent3), row3.Cell(7).Style.Fill.BackgroundColor);

        Assert.AreEqual(3, ws.ConditionalFormats.Count());
        Assert.IsTrue(ws.ConditionalFormats.Single(x => x.Range.RangeAddress.ToStringRelative() == "B1:B1").Values.Any(v => v.Value.Value == "G1" && v.Value.IsFormula));
        Assert.IsTrue(ws.ConditionalFormats.Single(x => x.Range.RangeAddress.ToStringRelative() == "B2:B2").Values.Any(v => v.Value.Value == "G2" && v.Value.IsFormula));
        Assert.IsTrue(ws.ConditionalFormats.Single(x => x.Range.RangeAddress.ToStringRelative() == "B3:B3").Values.Any(v => v.Value.Value == "G3" && v.Value.IsFormula));
    }

    [Test]
    public void CopyingConditionalFormats()
    {
        var wb = new XLWorkbook();
        IXLWorksheet ws = wb.Worksheets.Add("Sheet");

        FillRow(ws.Row(1));
        FillRow(ws.Row(2));
        FillRow(ws.Row(3));

        ((XLConditionalFormats)ws.ConditionalFormats).Consolidate();

        ws.Cell(5, 2).CopyFrom(ws.Row(2).Row(1, 7));

        Assert.AreEqual(2, ws.ConditionalFormats.Count());
        Assert.IsTrue(ws.ConditionalFormats.Single(x => x.Range.RangeAddress.ToStringRelative() == "B1:B3").Values.Any(v => v.Value.Value == "G1" && v.Value.IsFormula));
        Assert.IsTrue(ws.ConditionalFormats.Single(x => x.Range.RangeAddress.ToStringRelative() == "C5:C5").Values.Any(v => v.Value.Value == "H5" && v.Value.IsFormula));
    }

    [Test]
    public void CopyingConditionalFormatsDifferentWorksheets()
    {
        var wb = new XLWorkbook();
        var ws1 = wb.Worksheets.Add("Sheet1");
        var format = ws1.Range("A1:J2").AddConditionalFormat();

        var address = format.Ranges
                    .First()
                    .FirstCell()
                    .CellRight(4)
                    .Address
                    .ToStringRelative();

        format.WhenEquals("=" + address)
            .Fill
            .SetBackgroundColor(XLColor.Blue);

        var ws2 = wb.Worksheets.Add("Sheet2");

        ws2.FirstCell().CopyFrom(ws1.Range("B1:B4"));

        Assert.AreEqual(1, ws2.ConditionalFormats.Count());
        Assert.IsTrue(ws2.ConditionalFormats.All(x => x.Ranges.All(s => s.Worksheet == ws2)), "A conditional format was created for another worksheet.");
        Assert.IsTrue(ws2.ConditionalFormats
            .Single(x => x.Range.RangeAddress.ToStringRelative() == "A1:A2")
            .Values.Any(v => v.Value.Value == "E1" && v.Value.IsFormula), "The formula has not been transferred correctly.");

        Assert.AreEqual("Sheet1", ws1.ConditionalFormats.First().Ranges.First().Worksheet.Name);
        Assert.AreEqual("Sheet2", ws2.ConditionalFormats.First().Ranges.First().Worksheet.Name);
        Assert.AreEqual("A1:J2", ws1.ConditionalFormats.First().Ranges.ToSpaceList());
        Assert.AreEqual("A1:A2", ws2.ConditionalFormats.First().Ranges.ToSpaceList());
    }

    [Test]
    public void Copy_cell_format_with_some_components_already_used_in_target_workbook()
    {
        // Each workbook contains all used formats and their components. Each format in a workbook
        // must reference only registered instances from the workbook. When a format is copied
        // from another workbook, it must reuse components already existing (=equal to the copied
        // source component) in target workbook and register components that don't exist (=don't
        // have equal component) in the target workbook. Failure to do so will lead to an invalid
        // state and likely an exception during save.
        TestHelper.CreateSaveLoadAssert((_, ws) =>
        {
            using var otherWb = new XLWorkbook();
            var otherWs = otherWb.AddWorksheet();

            // Add same fill format to both ws1 and ws2
            ws.Cell("A1").Style.Fill.SetBackgroundColor(XLColor.Red);
            otherWs.Cell("A1").Style.Fill.SetBackgroundColor(XLColor.Red);

            // Cell format on otherWs is different from all formats on ws1
            otherWs.Cell("A1").Style.NumberFormat.Format = "Value[@]";

            // Copy format
            ws.Cell("B1").CopyFrom(otherWs.Cell("A1"));
        },
        (_, ws) =>
        {
            Assert.That(ws.Cell("B1").Style.Fill.BackgroundColor, Is.EqualTo(XLColor.Red));
            Assert.That(ws.Cell("B1").Style.NumberFormat.Format, Is.EqualTo("Value[@]"));
        });
    }

    [TestCase("A1:A4", "A2", "1 1 2 3 4")]
    [TestCase("A2:A4", "A1", "2 3 4 4 ")]
    [TestCase("A1:A4", "A1", "1 2 3 4 ")]
    [TestCase("A1:B4", "A2", "1 1 2 3 4")]
    [Issue("184")]
    public void Copy_to_an_overlapping_range_keeps_the_values(string source, string target, string expectedColumn)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var row = 1; row <= 4; ++row)
            ws.Cell(row, 1).Value = row;

        ws.Range(source).CopyTo(ws.Cell(target));

        Assert.AreEqual(expectedColumn, string.Join(" ", ws.Range("A1:A5").Cells().Select(cell => cell.Value.ToString())));
    }

    [Test]
    [Issue("184")]
    public void Copy_to_an_overlapping_range_with_a_blank_cell_clears_the_target()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("C3").Value = 3;
        ws.Cell("D4").Value = 4;

        ws.Range("A1:C3").CopyTo(ws.Cell("B2"));

        Assert.AreEqual(1, ws.Cell("A1").Value);
        Assert.AreEqual(1, ws.Cell("B2").Value);
        Assert.AreEqual(Blank.Value, ws.Cell("C3").Value);
        Assert.AreEqual(3, ws.Cell("D4").Value);
    }

    [Test]
    [Issue("184")]
    public void Copy_to_an_overlapping_range_copies_all_parts_of_the_cells()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("H1").Value = 1;
        ws.Cell("A1").FormulaA1 = "H1+1";
        ws.Cell("A1").Style.Font.Bold = true;
        ws.Cell("A2").Value = "Text";
        ws.Cell("A2").CreateComment().AddText("Note");
        ws.Cell("A2").SetHyperlink(new XLHyperlink("https://example.com/"));
        ws.Cell("A3").GetRichText().AddText("Rich").SetItalic();
        ws.SparklineGroups.Add("A3", "H3:K3");
        ws.Range("A4:B4").Merge();
        ws.Range("A1:A2").CreateDataValidation().Custom("H1>5");
        ws.Range("A1:A3").AddConditionalFormat().WhenIsTrue("H1>5").Fill.SetBackgroundColor(XLColor.Red);

        ws.Range("A1:B4").CopyTo(ws.Cell("A2"));

        Assert.AreEqual("H1+1", ws.Cell("A1").FormulaA1);
        Assert.AreEqual("H2+1", ws.Cell("A2").FormulaA1);
        Assert.IsFalse(ws.Cell("A2").HasComment);
        Assert.IsFalse(ws.Cell("A2").HasHyperlink);
        Assert.IsTrue(ws.Cell("A2").Style.Font.Bold);
        Assert.AreEqual("Text", ws.Cell("A3").Value);
        Assert.AreEqual("Note", ws.Cell("A3").GetComment().Text);
        Assert.AreEqual("https://example.com/", ws.Cell("A3").GetHyperlink().ExternalAddress!.ToString());
        Assert.IsFalse(ws.Cell("A3").HasSparkline);
        Assert.IsTrue(ws.Cell("A4").GetRichText().Single().Italic);
        Assert.AreEqual("H4:K4", ws.Cell("A4").Sparkline!.SourceData!.RangeAddress.ToString());
        Assert.AreEqual("A5:B5", ws.MergedRanges.Single().RangeAddress.ToString());

        var validations = ws.DataValidations.Select(dv => $"{dv.Ranges.Single().RangeAddress} {dv.Value}");
        CollectionAssert.AreEquivalent(new[] { "A1:A1 H1>5", "A2:A3 H2>5" }, validations);
        var formats = ws.ConditionalFormats.Select(cf => $"{cf.Ranges.Single().RangeAddress} {cf.Values[1]!.Value}");
        CollectionAssert.AreEquivalent(new[] { "A1:A1 H1>5", "A2:A4 H2>5" }, formats);
    }

    [Test]
    [Issue("184")]
    public void Copy_of_a_row_or_a_column_to_itself_keeps_the_values()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("B2").Value = 5;

        ws.Row(2).CopyTo(ws.Row(2));
        ws.Column(2).CopyTo(ws.Column(2));

        Assert.AreEqual(5, ws.Cell("B2").Value);
    }

    [Test]
    [Issue("184")]
    public void Copy_to_an_overlapping_range_keeps_array_formulas()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A2:B2").FormulaArrayA1 = "H2:I2";
        ws.Cell("A3").Value = 3;

        ws.Range("A2:B3").CopyTo(ws.Cell("A3"));

        Assert.AreEqual("A2:B2", ws.Cell("A2").FormulaReference!.ToString());
        Assert.AreEqual("A3:B3", ws.Cell("A3").FormulaReference!.ToString());
        Assert.AreEqual("H3:I3", ws.Cell("A3").FormulaA1.Trim('{', '}'));
        Assert.AreEqual(3, ws.Cell("A4").Value);
    }

    [Test]
    [Issue("184")]
    public void Copy_to_an_overlapping_range_keeps_a_dynamic_array_formula()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").SetDynamicFormulaA1("SEQUENCE(1,2)");
        wb.RecalculateAllFormulas();

        ws.Range("A1:B2").CopyTo(ws.Cell("A2"));
        wb.RecalculateAllFormulas();

        Assert.AreEqual(2, ws.Cell("B1").Value);
        Assert.AreEqual(1, ws.Cell("A2").Value);
        Assert.AreEqual(2, ws.Cell("B2").Value);
    }

    private static void FillRow(IXLRow row1)
    {
        row1.Cell(1).Style.Fill.SetBackgroundColor(XLColor.Red);
        row1.Cell(2).Style.Fill.SetBackgroundColor(XLColor.FromArgb(1, 1, 1));
        row1.Cell(3).Style.Fill.SetBackgroundColor(XLColor.FromHtml("#CCCCCC"));
        row1.Cell(4).Style.Fill.SetBackgroundColor(XLColor.FromIndex(26));
        row1.Cell(5).Style.Fill.SetBackgroundColor(XLColor.FromColor(Color.MediumSeaGreen));
        row1.Cell(6).Style.Fill.SetBackgroundColor(XLColor.FromName("Blue"));
        row1.Cell(7).Style.Fill.SetBackgroundColor(XLColor.FromTheme(XLThemeColor.Accent3));

        row1.Cell(2).AddConditionalFormat().WhenEquals("=" + row1.FirstCell().CellRight(6).Address.ToStringRelative()).Fill.SetBackgroundColor(XLColor.Blue);
    }
}
