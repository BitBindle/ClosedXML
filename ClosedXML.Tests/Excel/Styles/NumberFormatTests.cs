using ClosedXML.Excel;
using NUnit.Framework;
using System;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;

namespace ClosedXML.Tests.Excel.Styles
{
    public class NumberFormatTests
    {
        [Test]
        public void PreserveCellFormat()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                var table = new DataTable();
                table.Columns.Add("Date", typeof(DateTime));

                for (int i = 0; i < 10; i++)
                {
                    table.Rows.Add(new DateTime(2017, 1, 1).AddMonths(i));
                }

                ws.Column(1).Style.NumberFormat.Format = "yy-MM-dd";
                ws.Cell("A1").InsertData(table);
                Assert.AreEqual("yy-MM-dd", ws.Cell("A5").Style.DateFormat.Format);

                ws.Row(1).Style.NumberFormat.Format = "yy-MM-dd";
                ws.Cell("A1").InsertData(table.Rows, true);
                Assert.AreEqual("yy-MM-dd", ws.Cell("E1").Style.DateFormat.Format);
            }
        }

        [Test]
        public void TestExcelNumberFormats()
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");
                var c = ws.FirstCell()
                    .SetValue((41573.875));

                c.Style.NumberFormat.SetFormat("m/d/yy\\ h:mm;@");

                Assert.AreEqual("10/26/13 21:00", c.GetFormattedString());
            }
        }

        [Test]
        [SetCulture("en-US")]
        public void Cell_value_is_formatted_by_current_culture_unless_specified_otherwise()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cell = ws.Cell("A1").SetValue(10000.5);

            var currentCultureFormat = cell.GetFormattedString();
            Assert.AreEqual("10000.5", currentCultureFormat);

            var czechCultureFormat = cell.GetFormattedString(CultureInfo.GetCultureInfo("cs-CZ"));
            Assert.AreEqual("10000,5", czechCultureFormat);
        }

        [TestCase(46288, "[$-D07041E]d mmmm yyyy", "๒๓ กันยายน ๒๕๖๙")]
        [TestCase(46288, "[$-1B000000]d", "二十三")]
        [TestCase(46288, "[$-407]d. mmmm yyyy", "23. September 2026")]
        [TestCase(-1, "m/d/yyyy", "-1")]
        [TestCase(-5, "[<10]0.0;0", "-5.0")]
        [SetCulture("en-US")]
        public void Custom_format_code_gives_the_text_of_the_cell(double value, string format, string expected)
        {
            using var wb = new XLWorkbook();
            var cell = wb.AddWorksheet().Cell("A1").SetValue(value);
            cell.Style.NumberFormat.Format = format;

            Assert.AreEqual(expected, cell.GetFormattedString());
        }

        [Test]
        public void ReadAndWriteColumnNumberFormat()
        {
            using (var memoryStream = new MemoryStream())
            {
                using (var wb = new XLWorkbook())
                {
                    var ws = wb.AddWorksheet();
                    var sourceColumn = ws.Column(1);
                    sourceColumn.Style.NumberFormat.Format = "0.000";
                    wb.SaveAs(memoryStream);
                }

                memoryStream.Position = 0;

                using (var wb = new XLWorkbook(memoryStream))
                {
                    var column = wb.Worksheets.Single().Column(1);
                    Assert.AreEqual("0.000", column.Style.NumberFormat.Format);
                }
            }
        }

        [Test]
        public void XLNumberFormat_GetHashCode_IsCaseSensitive()
        {
            var numberFormatKey1 = new XLNumberFormat("MM");
            var numberFormatKey2 = new XLNumberFormat("mm");

            Assert.AreNotEqual(numberFormatKey1.GetHashCode(), numberFormatKey2.GetHashCode());
        }

        [Test]
        public void XLNumberFormat_Equals_IsCaseSensitive()
        {
            var numberFormatKey1 = new XLNumberFormat("MM");
            var numberFormatKey2 = new XLNumberFormat("mm");

            Assert.IsFalse(numberFormatKey1.Equals(numberFormatKey2));
        }

        [Test]
        public void AddCustomNumberFormatsToFileWithNonSequentialNumberFormatIds()
        {
            TestHelper.LoadModifyAndCompare(
                @"Other\NumberFormats\NonSequentialNumberFormatsIds-Input.xlsx",
                wb =>
                {
                    var ws = wb.Worksheet("Sheet1");

                    var format = "\"P\" #,##0.00; \"N\" #,##0.00;0;@";
                    ws.Cell(5, 1).Value = 1.2;
                    ws.Cell(5, 1).Style.NumberFormat.Format = format;
                    ws.Cell(5, 2).Value = -1.2;
                    ws.Cell(5, 2).Style.NumberFormat.Format = format;
                },
                @"Other\NumberFormats\NonSequentialNumberFormatsIds-Output.xlsx");
        }

        [Test]
        public void NumberFormatId_sets_format_to_predefined_format()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cellFormat = ws.Cell("A1").Style;
            const int predefinedFormatId = (int)XLPredefinedFormat.Number.Precision2;

            cellFormat.NumberFormat.NumberFormatId = predefinedFormatId;

            Assert.AreEqual(predefinedFormatId, cellFormat.NumberFormat.NumberFormatId);
            Assert.AreEqual("0.00", cellFormat.NumberFormat.Format);
        }

        [Test]
        public void NumberFormatId_throws_on_non_predefined_formats()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            Assert.Throws<ArgumentOutOfRangeException>(() => ws.Cell("A1").Style.NumberFormat.NumberFormatId = 160);
        }

        [TestCase("0.000000 Cute", -1)]
        [TestCase("0.00", XLPredefinedFormat.Number.Precision2)]
        public void Format_sets_number_format(string numberFormat, int numFmtId)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            ws.Cell("A1").Style.NumberFormat.Format = numberFormat;

            Assert.AreEqual(numberFormat, ws.Cell("A1").Style.NumberFormat.Format);
            Assert.AreEqual(numFmtId, ws.Cell("A1").Style.NumberFormat.NumberFormatId);
        }

        [Test]
        public void Number_format_can_be_set_by_assigning()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Style.NumberFormat.Format = "0.000";

            ws.Cell("A2").Style.NumberFormat = ws.Cell("A1").Style.NumberFormat;

            Assert.AreEqual("0.000", ws.Cell("A2").Style.NumberFormat.Format);
        }

        [Issue("330")]
        [TestCase("[h]:mm", true)]
        [TestCase("[HH]", true)]
        [TestCase("[Red][mm]:ss", true)]
        [TestCase("\"a[\"[ss]", true)]
        [TestCase("[=0]0;[h]:mm", true)]
        [TestCase("0;-0;[m]", true)]
        [TestCase("[=0]0;[h]:mm dd", false)]
        [TestCase("0;\\[h]", false)]
        [TestCase("h:mm", true)]
        [TestCase("[$-409]h:mm AM/PM;@", true)]
        [TestCase("hh:mm \"day\"", true)]
        [TestCase("hh:mm\\d_y*d", true)]
        [TestCase("", false)]
        [TestCase("0.00", false)]
        [TestCase("[Magenta]yyyy", false)]
        [TestCase("\"[h]\"0", false)]
        [TestCase("\\[h]", true)]
        [TestCase("hh:mm dd/mm/yyyy", false)]
        [TestCase("h:mm MMM", false)]
        [TestCase("ss D", false)]
        [TestCase("[h]:mm yy", false)]
        public void Format_with_time_and_without_date_is_a_time_format(string format, bool expected)
        {
            Assert.AreEqual(expected, new XLNumberFormat(format).HasTimeWithoutDate());
        }

        [Issue("343")]
        // Elapsed time
        [TestCase("[h]", XLDataType.TimeSpan)]
        [TestCase("[h]:mm", XLDataType.TimeSpan)]
        [TestCase("[hh]:mm", XLDataType.TimeSpan)]
        [TestCase("[HH]:MM", XLDataType.TimeSpan)]
        [TestCase("[h]:mm:ss", XLDataType.TimeSpan)]
        [TestCase("[m]", XLDataType.TimeSpan)]
        [TestCase("[mm]:ss", XLDataType.TimeSpan)]
        [TestCase("[s]", XLDataType.TimeSpan)]
        [TestCase("[ss].00", XLDataType.TimeSpan)]
        [TestCase("[h]\\:mm", XLDataType.TimeSpan)]
        [TestCase("[h] \"day\"", XLDataType.TimeSpan)]
        // Other brackets
        [TestCase("[Red][h]:mm", XLDataType.TimeSpan)]
        [TestCase("[>1][h]:mm", XLDataType.TimeSpan)]
        [TestCase("[$-409][h]:mm", XLDataType.TimeSpan)]
        [TestCase("[$-F400]h:mm:ss", XLDataType.TimeSpan)]
        [TestCase("[Magenta]0", XLDataType.Number)]
        [TestCase("[$h]0", XLDataType.Number)]
        [TestCase("[hm]0", XLDataType.Number)]
        [TestCase("[h", XLDataType.Number)]
        // The first section with a value decides.
        [TestCase("[=0]\"-\";[h]:mm", XLDataType.TimeSpan)]
        [TestCase("[h]:mm;[Red]-[h]:mm;@", XLDataType.TimeSpan)]
        [TestCase("0.00;[h]:mm", XLDataType.Number)]
        // A format with a date
        [TestCase("[h]:mm dd/mm/yyyy", XLDataType.DateTime)]
        [TestCase("dd [h]:mm", XLDataType.DateTime)]
        [TestCase("[mm]:ss dd/mm/yyyy", XLDataType.DateTime)]
        [TestCase("[mm]:ss;dd/mm/yyyy", XLDataType.DateTime)]
        [TestCase("[h]:mm mmm", XLDataType.DateTime)]
        [TestCase("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", XLDataType.DateTime)]
        [TestCase("[h]:mm;dd/mm/yyyy", XLDataType.DateTime)]
        // A month or a minute
        [TestCase("mm:ss", XLDataType.TimeSpan)]
        [TestCase("mm\\:ss", XLDataType.TimeSpan)]
        [TestCase("mm\"min\"ss", XLDataType.TimeSpan)]
        [TestCase("mm\\ss", XLDataType.TimeSpan)]
        [TestCase("mm_dss", XLDataType.TimeSpan)]
        [TestCase("mm\\s", XLDataType.DateTime)]
        [TestCase("mm_s", XLDataType.DateTime)]
        [TestCase("mm*s", XLDataType.DateTime)]
        [TestCase("mmmm \"s\"", XLDataType.DateTime)]
        [TestCase("mm\"s", XLDataType.DateTime)]
        [TestCase("mm\\", XLDataType.DateTime)]
        // A text, a width or a fill character has no meaning for the type.
        [TestCase("\"[h]\"0", XLDataType.Number)]
        [TestCase("\\[\\h]0", XLDataType.Number)]
        [TestCase("\\[h]", XLDataType.TimeSpan)]
        [TestCase("\\d0", XLDataType.Number)]
        [TestCase("_d*y0", XLDataType.Number)]
        [TestCase("\\\"0", XLDataType.Number)]
        [TestCase("\\", XLDataType.Number)]
        [TestCase("\"0", XLDataType.Number)]
        [TestCase("_-* #,##0.00\\ _€_-", XLDataType.Number)]
        public void Format_has_data_type(string format, XLDataType expected)
        {
            Assert.AreEqual(expected, new XLNumberFormat(format).GetNumberDataType());
        }

        [Test]
        public void Equal_compares_formats()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Style.NumberFormat.Format = "0.000";
            ws.Cell("A2").Style.NumberFormat.Format = "0.000";

            Assert.AreEqual(ws.Cell("A2").Style.NumberFormat, ws.Cell("A1").Style.NumberFormat);
        }

        /// <summary>
        /// Excel accepts a different format code for a predefined id, for example the code of a language. Other programs write their own
        /// formats from the id 0. No id is larger than the largest id.
        /// </summary>
        [TestCase("164")]
        [TestCase("2147483647")]
        public void File_can_replace_predefined_number_formats(string integerId)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            string[] formats = [@"dd\.mm\.yyyy", "0.0000", "0", "@"];
            for (var i = 0; i < formats.Length; i++)
                ws.Cell(1, i + 1).SetValue(1).Style.NumberFormat.Format = formats[i];

            using var saved = PackageEditor.Save(wb);

            // The own formats get the ids 0 and 1, and the predefined format with the id 1 gets the id 164.
            using var file = PackageEditor.Edit(saved, "xl/styles.xml", xml =>
            {
                xml = xml.Replace("numFmtId=\"0\"", "numFmtId=\"general\"").Replace("numFmtId=\"1\"", "numFmtId=\"integer\"");
                xml = xml.Replace("numFmtId=\"164\"", "numFmtId=\"0\"").Replace("numFmtId=\"165\"", "numFmtId=\"1\"");
                return xml.Replace("numFmtId=\"general\"", "numFmtId=\"2\"").Replace("numFmtId=\"integer\"", $"numFmtId=\"{integerId}\"")
                    .Replace("</numFmts>", $"<numFmt numFmtId=\"{integerId}\" formatCode=\"0\"/></numFmts>").Replace("<numFmts count=\"2\"", "<numFmts count=\"3\"");
            });
            using var loaded = new XLWorkbook(file);
            loaded.Worksheets.Single().Cell("A2").SetValue(1).Style.NumberFormat.Format = "0.000000";
            loaded.Worksheets.Single().Cell("A3").SetValue(1).Style.NumberFormat.Format = "0.0000000";
            using var savedAgain = PackageEditor.Save(loaded);
            using var loadedAgain = new XLWorkbook(savedAgain);

            foreach (var workbook in new[] { loaded, loadedAgain })
            {
                var cells = workbook.Worksheets.Single().Row(1);
                CollectionAssert.AreEqual(formats, Enumerable.Range(1, formats.Length).Select(column => cells.Cell(column).Style.NumberFormat.Format));
                Assert.AreEqual("0.0000000", workbook.Worksheets.Single().Cell("A3").Style.NumberFormat.Format);
            }
        }
    }
}
