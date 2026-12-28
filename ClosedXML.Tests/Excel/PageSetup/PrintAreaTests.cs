using ClosedXML.Excel;
using System;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using NUnit.Framework;
using System.Linq;

namespace ClosedXML.Tests.Excel
{
    [TestFixture]
    public class PrintAreaTests
    {
        [Test]
        [TestCase("A1:B2")]
        [TestCase("A1:B2", "D3:D5")]
        public void CanLoadWorksheetWithMultiplePrintAreas(params string[] printAreaRangeAddresses)
        {
            TestHelper.CreateSaveLoadAssert(
                (_, ws) =>
                {
                    foreach (var printAreaRangeAddress in printAreaRangeAddresses)
                        ws.PageSetup.PrintAreas.Add(printAreaRangeAddress);
                },
                (_, ws) =>
                {
                    var actualPrintAddresses = ws.PageSetup.PrintAreas.Select(pa => pa.RangeAddress.ToStringRelative());
                    CollectionAssert.AreEqual(printAreaRangeAddresses, actualPrintAddresses);
                });
        }

        // Without apostrophes, Excel reads the name as a logical value or as a reference.
        [TestCase("TRUE")]
        [TestCase("A1.B2")]
        [TestCase("R2D2")]
        public void Sheet_name_has_the_necessary_apostrophes_in_the_file(string sheetName)
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet(sheetName).PageSetup.PrintAreas.Add("A1:B2");
            using var stream = new MemoryStream();
            wb.SaveAs(stream, validate: true);

            using (var document = SpreadsheetDocument.Open(stream, false))
                Assert.AreEqual($"'{sheetName}'!$A$1:$B$2", document.WorkbookPart!.Workbook!.DefinedNames!.InnerText);

            using var loaded = new XLWorkbook(stream);
            Assert.AreEqual("A1:B2", loaded.Worksheet(1).PageSetup.PrintAreas.Single().RangeAddress.ToStringRelative());
        }

        [Test]
        [Issue("64")]
        public void Add_throws_for_unknown_range_name()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            Assert.Throws<ArgumentException>(() => ws.PageSetup.PrintAreas.Add("NoSuchName"));
        }
    }
}
