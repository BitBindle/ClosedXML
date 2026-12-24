using System;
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

        [TestCase(true)]
        [TestCase(false)]
        public void Conditional_format_that_user_removes_and_adds_again_is_the_last_one(bool consolidate)
        {
            using var original = new MemoryStream();
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A10").AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
            ws.Range("A1:A10").AddConditionalFormat().WhenIsTop(3).Fill.SetBackgroundColor(XLColor.Red);
            ws.Range("A1:A10").AddConditionalFormat().WhenIsTrue("A1=1").Fill.SetBackgroundColor(XLColor.Blue);
            Assert.AreEqual(new[] { "cellIs", "top10", "expression" }, Save(wb, original, consolidate));

            var first = ws.ConditionalFormats.First();
            ws.ConditionalFormats.Remove(cf => cf == first);
            ws.ConditionalFormats.Add(first);

            using var saved = new MemoryStream();
            Assert.AreEqual(new[] { "top10", "expression", "cellIs" }, Save(wb, saved, consolidate));
        }

        [TestCase(true)]
        [TestCase(false)]
        public void Pivot_table_format_stays_between_the_formats_of_the_sheet(bool consolidate)
        {
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = (XLWorksheet)wb.AddWorksheet();
                ws.Cell("A1").InsertData(new[] { ("Name", "Value"), ("a", "1"), ("b", "2") });
                var pivotTable = (XLPivotTable)ws.PivotTables.Add("Pivot", ws.Cell("E1"), ws.Range("A1:B3"));
                pivotTable.RowLabels.Add("Name");
                pivotTable.Values.Add("Value");

                ws.Range("A1:A10").AddConditionalFormat().WhenIsTop(3).Fill.SetBackgroundColor(XLColor.Red);
                var pivotFormat = new XLConditionalFormat(ws, new XLAreaList(new Area(2, 6, 3, 6))) { Priority = 1 };
                pivotFormat.WhenIsUnique().Fill.SetBackgroundColor(XLColor.Yellow);
                pivotTable.AddConditionalFormat(new XLPivotConditionalFormat(pivotFormat));
                ws.Range("A1:A10").AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
                ws.ConditionalFormats.Last<XLConditionalFormat>().Priority = 2;
                Assert.AreEqual(new[] { "top10", "uniqueValues", "cellIs" }, Save(wb, original, consolidate));
            }

            using (var wb = new XLWorkbook(original))
            {
                using var saved = new MemoryStream();
                Assert.AreEqual(new[] { "top10", "uniqueValues", "cellIs" }, Save(wb, saved, consolidate));
            }
        }

        // The formats 1 and 3 are equal. At an equal priority, the format of the pivot table is after the format of the sheet.
        [TestCase("A2:A2", 2, new[] { "A1:A1", "A2:A2 pivot", "A2:A2" })]
        [TestCase("A1:A1", 2, new[] { "A1:A1", "A1:A1 pivot", "A2:A2" })]
        [TestCase("A2:F9", 2, new[] { "A1:A1", "A2:F9 pivot", "A2:A2" })]
        [TestCase("F2:F9", 2, new[] { "A1:A2", "F2:F9 pivot" })]
        [TestCase("A2:A2", 1, new[] { "A1:A1", "A2:A2 pivot", "A2:A2" })]
        [TestCase("A2:A2", 3, new[] { "A1:A2", "A2:A2 pivot" })]
        [Issue("202")]
        public void Consolidation_does_not_join_formats_over_a_pivot_table_format(string pivotArea, int pivotPriority, string[] expected)
        {
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = (XLWorksheet)wb.AddWorksheet();
                ws.Cell("J1").InsertData(new[] { ("Name", "Value"), ("a", "1"), ("b", "2") });
                var pivotTable = (XLPivotTable)ws.PivotTables.Add("Pivot", ws.Cell("M1"), ws.Range("J1:K3"));
                pivotTable.RowLabels.Add("Name");
                pivotTable.Values.Add("Value");

                ws.Range("A1").AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
                ws.Range("A2").AddConditionalFormat().WhenGreaterThan(5).Fill.SetBackgroundColor(XLColor.Green);
                ws.ConditionalFormats.Last<XLConditionalFormat>().Priority = 3;
                var pivotFormat = new XLConditionalFormat(ws, new XLAreaList(Area.Parse(pivotArea))) { Priority = pivotPriority };
                pivotFormat.WhenGreaterThan(1).Fill.SetBackgroundColor(XLColor.Yellow);
                pivotTable.AddConditionalFormat(new XLPivotConditionalFormat(pivotFormat));
                wb.SaveAs(original, new SaveOptions { ConsolidateConditionalFormatRanges = true, ValidatePackage = true });
            }

            Assert.AreEqual(expected, GetAreas(original));

            using var loaded = new XLWorkbook(original);
            using var saved = new MemoryStream();
            loaded.SaveAs(saved, new SaveOptions { ConsolidateConditionalFormatRanges = true, ValidatePackage = true });
            Assert.AreEqual(expected, GetAreas(saved));

            static IEnumerable<string> GetAreas(MemoryStream stream)
            {
                using var package = SpreadsheetDocument.Open(stream, false);
                return package.WorkbookPart!.WorksheetParts.Single().Worksheet!
                    .Descendants<ConditionalFormattingRule>()
                    .OrderBy(rule => rule.Priority!.Value)
                    .Select(rule => (ConditionalFormatting)rule.Parent!)
                    .Select(element => element.SequenceOfReferences!.InnerText + (element.Pivot is not null ? " pivot" : string.Empty))
                    .ToList();
            }
        }

        private static readonly object[] ChangesOfInvalidFormula =
        {
            new object[] { "C1:C10", 1, (Action<IXLWorksheet>)(ws => ws.Range("A1:A10").CopyTo(ws.Cell("C1"))) },
            new object[] { "C1:C1", 1, (Action<IXLWorksheet>)(ws => ws.Cell("C1").CopyFrom(ws.Cell("B1"))) },
            new object[] { "A1:A10", 2, (Action<IXLWorksheet>)(ws => ws.CopyTo("Copy")) },
            new object[] { "A2:A11", 1, (Action<IXLWorksheet>)(ws => ws.Row(1).InsertRowsAbove(1)) },
            new object[] { "A1:A9", 1, (Action<IXLWorksheet>)(ws => ws.Row(1).Delete()) },
            new object[] { "B1:B10", 1, (Action<IXLWorksheet>)(ws => ws.Column(1).InsertColumnsBefore(1)) },
        };

        [TestCaseSource(nameof(ChangesOfInvalidFormula))]
        [Issue("202")]
        public void Copy_and_shift_keep_the_text_of_an_invalid_formula(string expectedArea, int sheet, Action<IXLWorksheet> change)
        {
            using var original = new MemoryStream();
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                ws.Range("A1:A10").AddConditionalFormat().WhenIsTrue("SUM(A1").Fill.SetBackgroundColor(XLColor.Red);
                ws.Range("B1:B1").AddConditionalFormat().WhenIsTrue("SUM(A1").Fill.SetBackgroundColor(XLColor.Red);
                wb.SaveAs(original);
            }

            using var loaded = new XLWorkbook(original);
            change(loaded.Worksheet(1));
            using var saved = new MemoryStream();
            loaded.SaveAs(saved);

            using var reloaded = new XLWorkbook(saved);
            var formats = reloaded.Worksheet(sheet).ConditionalFormats.ToList();
            Assert.That(formats.SelectMany(format => format.Ranges).Select(range => range.RangeAddress.ToString()), Has.Member(expectedArea));
            Assert.That(formats.Select(format => format.Values[1].Value), Is.All.EqualTo("SUM(A1"));
        }

        [Test]
        public void Consolidation_joins_equal_formats_and_does_not_change_a_format_with_an_invalid_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            for (var row = 1; row <= 3; ++row)
            {
                ws.Cell(row, 1).AsRange().AddConditionalFormat().WhenIsTrue($"A{row}=1").Fill.SetBackgroundColor(XLColor.Red);
                ws.Cell(4 - row, 3).AsRange().AddConditionalFormat().WhenIsTrue("SUM(A1").Fill.SetBackgroundColor(XLColor.Red);
                ws.Cell(row, 5).AsRange().AddConditionalFormat().WhenBetween(row, 10).Fill.SetBackgroundColor(XLColor.Red);
            }

            var severalAreas = ws.Range("G5").AddConditionalFormat();
            severalAreas.WhenIsTrue("=G5>1+").Fill.SetBackgroundColor(XLColor.Red);
            severalAreas.Ranges = new[] { ws.Range("G5"), ws.Range("G1") };

            using var ms = new MemoryStream();
            wb.SaveAs(ms);

            // The first area is the anchor of the formula, so the order of the areas stays.
            using var package = SpreadsheetDocument.Open(ms, false);
            var rules = package.WorkbookPart!.WorksheetParts.Single().Worksheet!
                .Descendants<ConditionalFormattingRule>()
                .OrderBy(rule => rule.Priority!.Value)
                .Select(rule => $"{((ConditionalFormatting)rule.Parent!).SequenceOfReferences!.InnerText} {rule.GetFirstChild<Formula>()!.Text}");
            var expected = new[]
            {
                "A1:A3 A1=1",
                "C3:C3 SUM(A1", "E1:E1 1",
                "C2:C2 SUM(A1", "E2:E2 2",
                "C1:C1 SUM(A1", "E3:E3 3",
                "G5:G5 G1:G1 G5>1+",
            };
            Assert.AreEqual(expected, rules);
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
