using System.Collections.Generic;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.ConditionalFormats
{
    [TestFixture]
    [Issue("187")]
    public class ConditionalFormatSaveTests
    {
        [TestCase(true)]
        [TestCase(false)]
        public void Load_and_save_keep_the_order_of_conditional_formats(bool consolidate)
        {
            // The save consolidates the format CellIs, but not the format Top10.
            var expected = new[] { "top10", "cellIs", "expression", "uniqueValues" };
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var range = wb.AddWorksheet().Range("A1:A10");
                range.AddConditionalFormat().WhenIsTop(3).Fill.SetBackgroundColor(XLColor.Red);
                range.AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
                range.AddConditionalFormat().WhenIsTrue("A1=1").Fill.SetBackgroundColor(XLColor.Blue);
                range.AddConditionalFormat().WhenIsUnique().Fill.SetBackgroundColor(XLColor.Yellow);
                Assert.AreEqual(expected, Save(wb, original, consolidate));
            }

            using var second = new MemoryStream();
            using (var wb = new XLWorkbook(original))
            {
                Assert.AreEqual(expected, Save(wb, second, consolidate));

                using var third = new MemoryStream();
                Assert.AreEqual(expected, Save(wb, third, consolidate));
            }

            using (var wb = new XLWorkbook(second))
            {
                using var fourth = new MemoryStream();
                Assert.AreEqual(expected, Save(wb, fourth, consolidate));
            }
        }

        [TestCase(true)]
        [TestCase(false)]
        public void New_conditional_format_is_after_the_formats_of_the_file(bool consolidate)
        {
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var range = wb.AddWorksheet().Range("A1:A10");
                range.AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
                range.AddConditionalFormat().WhenIsTop(3).Fill.SetBackgroundColor(XLColor.Red);
                Save(wb, original, consolidate);
            }

            using (var wb = new XLWorkbook(original))
            {
                var ws = wb.Worksheet(1);
                ws.Range("A1:A10").AddConditionalFormat().WhenIsTrue("A1=1").Fill.SetBackgroundColor(XLColor.Blue);
                ws.Range("A1:A10").AddConditionalFormat().WhenIsUnique().Fill.SetBackgroundColor(XLColor.Yellow);

                using var saved = new MemoryStream();
                Assert.AreEqual(new[] { "cellIs", "top10", "expression", "uniqueValues" }, Save(wb, saved, consolidate));
            }
        }

        [TestCase(true)]
        [TestCase(false)]
        public void Copied_conditional_formats_keep_their_order(bool consolidate)
        {
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var range = wb.AddWorksheet().Range("A1:A10");
                range.AddConditionalFormat().WhenIsTop(3).Fill.SetBackgroundColor(XLColor.Red);
                range.AddConditionalFormat().WhenIsTrue("A1=1").Fill.SetBackgroundColor(XLColor.Blue);
                Save(wb, original, consolidate);
            }

            using (var wb = new XLWorkbook(original))
            {
                var ws = wb.Worksheet(1);
                ws.Range("A1:A10").CopyTo(ws.Cell("C1"));

                using var saved = new MemoryStream();
                Assert.AreEqual(new[] { "top10", "expression", "top10", "expression" }, Save(wb, saved, consolidate));
                Assert.AreEqual(new[] { "A1:A10", "A1:A10", "C1:C10", "C1:C10" },
                    ws.ConditionalFormats.Select(cf => cf.Range.RangeAddress.ToString()));
            }
        }

        [Test]
        public void Formula_for_last_week_finds_the_seven_days_before_this_week()
        {
            var formulas = GetTimePeriodFormulas(XLTimePeriod.LastWeek, XLTimePeriod.ThisWeek);

            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var dayOfWeek = (int)ws.Evaluate("WEEKDAY(TODAY())").GetNumber();
            for (var daysAgo = -1; daysAgo <= 15; ++daysAgo)
            {
                ws.Cell("A1").FormulaA1 = $"TODAY()-{daysAgo}";
                Assert.AreEqual(daysAgo >= dayOfWeek && daysAgo < dayOfWeek + 7, ws.Evaluate(formulas[0]).GetBoolean(), $"Last week, {daysAgo} days ago");
                Assert.AreEqual(daysAgo >= dayOfWeek - 7 && daysAgo < dayOfWeek, ws.Evaluate(formulas[1]).GetBoolean(), $"This week, {daysAgo} days ago");
            }
        }

        [Test]
        public void Color_scale_keeps_the_colors_after_a_save_and_a_load()
        {
            using var ms = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                wb.AddWorksheet().Range("A1:A10").AddConditionalFormat().ColorScale()
                    .LowestValue(XLColor.FromTheme(XLThemeColor.Accent1, 0.4))
                    .Midpoint(XLCFContentType.Percent, 50, XLColor.FromTheme(XLThemeColor.Accent2))
                    .HighestValue(XLColor.FromArgb(0x112233));
                wb.SaveAs(ms, validate: true);
            }

            using var loaded = new XLWorkbook(ms);
            var colors = loaded.Worksheet(1).ConditionalFormats.Single().Colors;
            Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent1, 0.4), colors[1]);
            Assert.AreEqual(XLColor.FromTheme(XLThemeColor.Accent2), colors[2]);
            Assert.AreEqual(XLColor.FromArgb(0x112233), colors[3]);
        }

        /// <summary>
        /// Saves the workbook and returns the types of the rules of the first sheet in the order of the priority.
        /// </summary>
        private static List<string> Save(XLWorkbook wb, MemoryStream stream, bool consolidate)
        {
            wb.SaveAs(stream, new SaveOptions { ConsolidateConditionalFormatRanges = consolidate, ValidatePackage = true });
            var rules = GetRules(stream);
            Assert.AreEqual(Enumerable.Range(1, rules.Count), rules.Select(rule => rule.Priority.Value));
            return rules.Select(rule => rule.Type.InnerText).ToList();
        }

        private static List<ConditionalFormattingRule> GetRules(MemoryStream stream)
        {
            using var document = SpreadsheetDocument.Open(stream, false);
            return document.WorkbookPart.WorksheetParts.Single().Worksheet
                .Descendants<ConditionalFormattingRule>()
                .OrderBy(rule => rule.Priority.Value)
                .ToList();
        }

        private static List<string> GetTimePeriodFormulas(params XLTimePeriod[] periods)
        {
            using var ms = new MemoryStream();
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            foreach (var period in periods)
                ws.Range("A1:A10").AddConditionalFormat().WhenDateIs(period).Fill.SetBackgroundColor(XLColor.Red);

            wb.SaveAs(ms);
            return GetRules(ms).Select(rule => rule.GetFirstChild<Formula>().Text).ToList();
        }
    }
}
