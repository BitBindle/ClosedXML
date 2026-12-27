using ClosedXML.Excel;
using NUnit.Framework;
using System;
using System.Linq;

namespace ClosedXML.Tests.Excel.ConditionalFormats
{
    [TestFixture]
    public class ConditionalFormatCopyTests
    {
        [Test]
        public void StylesAreCreatedDuringCopy()
        {
            var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet");
            var format = ws.Range("A1:A1").AddConditionalFormat();
            format.WhenEquals("=" + format.Ranges.First().FirstCell().CellRight(4).Address.ToStringRelative()).Fill
                  .SetBackgroundColor(XLColor.Blue);

            var wb2 = new XLWorkbook();
            var ws2 = wb2.Worksheets.Add("Sheet2");
            ws2.FirstCell().CopyFrom(ws.FirstCell());
            Assert.That(ws2.ConditionalFormats.First().Style.Fill.BackgroundColor, Is.EqualTo(XLColor.Blue)); //Added blue style
        }

        [Test]
        public void CopyConditionalFormatSingleWorksheet()
        {
            var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet");
            var format = ws.Range("A1:A1").AddConditionalFormat();
            format.WhenEquals("=" + format.Ranges.First().FirstCell().CellRight(4).Address.ToStringRelative()).Fill
                .SetBackgroundColor(XLColor.Blue);

            ws.Cell("A1").CopyTo("B2");

            Assert.AreEqual(1, ws.ConditionalFormats.Count());
            Assert.AreEqual("A1:A1 B2:B2", ws.ConditionalFormats.First().Ranges.ToSpaceList());
        }

        /// <summary>
        /// Excel 16 gives the result of the first case.
        /// </summary>
        [TestCase("A1>5", "C1", "B1048576>5")]
        [TestCase("=A1>5", "A2", "XFD1>5")]
        [TestCase("SUM(A1:B2)>5", "C1", "SUM(B1048576:C1)>5")]
        [TestCase("SUM($A1:A$1,A:A,1:1)>5", "A1", "SUM($A1048576:XFD$1,XFD:XFD,1048576:1048576)>5")]
        [TestCase("SUM(Other!A1,'Sheet:Other'!A1,!A1,[1]Other!A1,'[1]Other:Last'!A1,Name)>5", "C1", "SUM(Other!B1048576,Sheet:Other!B1048576,!B1048576,[1]Other!B1048576,[1]Other:Last!B1048576,Name)>5")]
        [Issue("221")]
        public void Reference_of_a_copy_continues_at_the_other_side_of_the_sheet(string formula, string target, string expectedFormula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet");
            ws.Range("B2:B5").AddConditionalFormat().WhenIsTrue(formula).Fill.SetBackgroundColor(XLColor.Red);
            ws.Range("B2:B5").CreateDataValidation().Custom(formula);

            ws.Range("B2:B2").CopyTo(ws.Cell(target));

            var format = ws.ConditionalFormats.Single(x => x.Ranges.Single().Contains(target));
            Assert.AreEqual(expectedFormula, format.Values.Single().Value.Value);
            Assert.AreEqual(formula.StartsWith("=") ? "=" + expectedFormula : expectedFormula, ws.Cell(target).GetDataValidation().Value);
        }

        [Test]
        public void CopyConditionalFormatSameRange()
        {
            var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet");
            var format = ws.Range("A1:C3").AddConditionalFormat();
            format.WhenEquals("=" + format.Ranges.First().FirstCell().CellRight(4).Address.ToStringRelative()).Fill
                .SetBackgroundColor(XLColor.Blue);

            ws.Cell("A1").CopyTo("B2");

            Assert.AreEqual(1, ws.ConditionalFormats.Count());
            Assert.AreEqual("A1:C3", ws.ConditionalFormats.First().Ranges.ToSpaceList());
        }

        [Test]
        public void CopyConditionalFormatsDifferentWorksheets()
        {
            var wb = new XLWorkbook();
            var ws1 = wb.Worksheets.Add("Sheet1");
            var format = ws1.Range("A1:A1").AddConditionalFormat();
            format.WhenEquals("=" + format.Ranges.First().FirstCell().CellRight(4).Address.ToStringRelative()).Fill
                .SetBackgroundColor(XLColor.Blue);
            var ws2 = wb.Worksheets.Add("Sheet2");
            var otherCell = ws2.Cell("B2");

            ws1.Cell("A1").CopyTo(otherCell);

            Assert.AreEqual(1, ws1.ConditionalFormats.Count());
            Assert.AreEqual("Sheet1!A1:A1", ws1.ConditionalFormats.First().Ranges.ToSpaceList(true));

            Assert.AreEqual(1, ws2.ConditionalFormats.Count());
            Assert.AreEqual("Sheet2!B2:B2", ws2.ConditionalFormats.First().Ranges.ToSpaceList(true));
        }

        [Test]
        public void FullCopyConditionalFormatSameWorksheet()
        {
            var wb = new XLWorkbook();
            var ws1 = wb.Worksheets.Add("Sheet1");
            var format = (XLConditionalFormat)ws1.Range("A1:A1").AddConditionalFormat();
            format.WhenEquals("=" + format.Ranges.First().FirstCell().CellRight(4).Address.ToStringRelative()).Fill
                .SetBackgroundColor(XLColor.Blue);

            TestDelegate action = () => format.CopyTo(ws1);

            Assert.Throws(typeof(InvalidOperationException), action);
        }

        [Test]
        public void FullCopyConditionalFormatDifferentWorksheets()
        {
            var wb = new XLWorkbook();
            var ws1 = wb.Worksheets.Add("Sheet1");
            var format = (XLConditionalFormat)ws1.Range("A1:C3").AddConditionalFormat();
            format.WhenEquals("=" + format.Ranges.First().FirstCell().CellRight(4).Address.ToStringRelative()).Fill
                .SetBackgroundColor(XLColor.Blue);
            var ws2 = wb.Worksheets.Add("Sheet2");

            format.CopyTo(ws2);

            Assert.AreEqual(1, ws1.ConditionalFormats.Count());
            Assert.AreEqual("Sheet1!A1:C3", ws1.ConditionalFormats.First().Ranges.ToSpaceList(true));

            Assert.AreEqual(1, ws2.ConditionalFormats.Count());
            Assert.AreEqual("Sheet2!A1:C3", ws2.ConditionalFormats.First().Ranges.ToSpaceList(true));
        }

        [Test]
        [Issue("64")]
        public void Color_scale_without_values_can_be_copied()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Range("A1:A3").AddConditionalFormat().ColorScale().LowestValue(XLColor.Red).HighestValue(XLColor.Blue);

            ws.Range("A1:A3").CopyTo(ws.Cell("C1"));

            Assert.AreEqual(2, ws.ConditionalFormats.Count());
            var copy = ws.ConditionalFormats.Single(cf => cf.Ranges.Single().RangeAddress.ToString() == "C1:C3");
            Assert.IsNull(copy.Values[1]);
            Assert.IsNull(copy.Values[2]);
            Assert.AreEqual(XLColor.Blue, copy.Colors[2]);
        }

        [Test]
        [Issue("64")]
        public void Color_scale_without_values_can_be_copied_to_other_worksheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            var cf = ws.Range("A1:A3").AddConditionalFormat();
            cf.ColorScale().LowestValue(XLColor.Red).HighestValue(XLColor.Blue);
            var otherWs = wb.AddWorksheet();

            var copy = cf.CopyTo(otherWs);

            Assert.IsNull(copy.Values[1]);
            Assert.IsNull(copy.Values[2]);
        }
    }
}
