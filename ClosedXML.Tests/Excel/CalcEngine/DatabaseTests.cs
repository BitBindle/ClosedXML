using System.Collections.Generic;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    /// <summary>
    /// The database is the example from the documentation of the database functions of Excel.
    /// </summary>
    [TestFixture]
    [SetCulture("en-US")]
    public class DatabaseTests
    {
        // A1:F3 are the criteria, A5:E11 is the database.
        [TestCase("DSUM(A5:E11,\"Profit\",A1:A2)", 225)]
        [TestCase("DSUM(A5:E11,\"Profit\",A1:F3)", 248)]
        [TestCase("DSUM(A5:E11,\"pROFIT\",A1:F3)", 248)] // The case of a label doesn't matter
        [TestCase("DSUM(A5:E11,5.9,A1:F3)", 248)] // The number of the field is truncated
        [TestCase("DSUM(A5:E11,\"Profit\",B1:B4)", 503)] // The blank last row selects all records
        [TestCase("DAVERAGE(A5:E11,\"Yield\",A1:B2)", 12)]
        [TestCase("DAVERAGE(A5:E11,3,A5:E11)", 13)]
        [TestCase("DCOUNT(A5:E11,\"Age\",A1:F2)", 1)]
        [TestCase("DCOUNT(A5:E11,\"Tree\",A1:A2)", 0)] // A text is not a number
        [TestCase("DCOUNT(A5:E11,,A1:A3)", 5)] // Without a field, count the records
        [TestCase("DCOUNTA(A5:E11,\"Tree\",A1:A2)", 3)]
        [TestCase("DGET(A5:E11,\"Yield\",A1:F2)", 10)]
        [TestCase("DMAX(A5:E11,\"Profit\",A1:A3)", 105)]
        [TestCase("DMIN(A5:E11,\"Profit\",A1:B2)", 75)]
        [TestCase("DPRODUCT(A5:E11,\"Yield\",A1:B2)", 140)]
        [TestCase("DSTDEV(A5:E11,\"Yield\",A1:A3)", 2.96647939483827)]
        [TestCase("DSTDEVP(A5:E11,\"Yield\",A1:A3)", 2.65329983228432)]
        [TestCase("DVAR(A5:E11,\"Yield\",A1:A3)", 8.8)]
        [TestCase("DVARP(A5:E11,\"Yield\",A1:A3)", 7.04)]
        public void Function_uses_selected_records(string formula, double expected)
        {
            using var wb = CreateWorkbook();
            var actual = wb.Worksheet(1).Evaluate(formula);
            Assert.That(actual.GetNumber(), Is.EqualTo(expected).Within(XLHelper.Epsilon));
        }

        [TestCase("DGET(A5:E11,\"Yield\",A1:A3)", XLError.NumberInvalid)] // Several records
        [TestCase("DGET(A5:E11,\"Yield\",H1:H2)", XLError.IncompatibleValue)] // No record
        [TestCase("DGET(A5:E11,,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DGET(A5:E11,6,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DAVERAGE(A5:E11,\"Yield\",H1:H2)", XLError.DivisionByZero)]
        [TestCase("DSUM(A5:E11,,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,\"Nothing\",A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,0,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,6,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,#N/A,A1:A2)", XLError.NoValueAvailable)]
        [TestCase("DSUM(A5:E11,\"Profit\",A1:F1)", XLError.IncompatibleValue)] // Only labels
        [TestCase("DSUM(A5:E11,\"Profit\",A1)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5,\"Profit\",A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(#DIV/0!,\"Profit\",A1:A2)", XLError.DivisionByZero)]
        [TestCase("DSUM(A5:E11,\"Profit\",#DIV/0!)", XLError.DivisionByZero)]
        [TestCase("DSUM(A5:E11,\"Profit\",G1:G2)", XLError.IncompatibleValue)] // The engine can't calculate a formula criterion
        [TestCase("DCOUNT(A5:E11,9,A1:A2)", XLError.IncompatibleValue)]
        public void Function_error(string formula, XLError expected)
        {
            using var wb = CreateWorkbook();
            Assert.That(wb.Worksheet(1).Evaluate(formula), Is.EqualTo((XLCellValue)expected));
        }

        [TestCase("DSUM(A5:E11,\"Profit\",H1:H2)", 0)]
        [TestCase("DMAX(A5:E11,\"Profit\",H1:H2)", 0)]
        [TestCase("DPRODUCT(A5:E11,\"Profit\",H1:H2)", 0)]
        public void Aggregate_of_no_record_is_zero(string formula, double expected)
        {
            using var wb = CreateWorkbook();
            Assert.That(wb.Worksheet(1).Evaluate(formula), Is.EqualTo((XLCellValue)expected));
        }

        [TestCase("Dav", 2)] // Starts with the text
        [TestCase("dav", 2)]
        [TestCase("=Dav", 0)] // Equal to the text
        [TestCase("=Davis", 1)]
        [TestCase("<>Davis", 2)]
        [TestCase("*vol", 1)] // A wildcard also matches the start of the text
        [TestCase("=?u*", 1)]
        [TestCase("Dav~", 2)] // The ~ escapes nothing
        [TestCase("Dav~~", 0)] // The text of the pattern is Dav~
        public void Text_criterion_without_comparison_matches_start_of_text(string criterion, int expectedCount)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { "Name", "Davolio", "Davis", "Buchanan" });
            ws.Cell("C1").Value = "Name";
            ws.Cell("C2").Value = criterion;

            Assert.That(ws.Evaluate("DCOUNTA(A1:A4,\"Name\",C1:C2)"), Is.EqualTo((XLCellValue)expectedCount));
        }

        [Test]
        public void Error_in_field_of_selected_record_is_result()
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            ws.Cell("E7").Value = XLError.NoValueAvailable;

            Assert.That(ws.Evaluate("DSUM(A5:E11,\"Profit\",A1:A2)"), Is.EqualTo((XLCellValue)225));
            Assert.That(ws.Evaluate("DSUM(A5:E11,\"Profit\",A1:A3)"), Is.EqualTo((XLCellValue)XLError.NoValueAvailable));
            Assert.That(ws.Evaluate("DCOUNT(A5:E11,\"Profit\",A1:A3)"), Is.EqualTo((XLCellValue)4));
        }

        [Test]
        public void Formula_criterion_is_reported_as_engine_difference()
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            ws.Cell("J1").FormulaA1 = "DSUM(A5:E11,\"Profit\",G1:G2)";

            var records = new List<XLCalculationRecord>();
            wb.RecalculateAllFormulas(new List<IXLCell>(), records);

            Assert.That(records, Has.One.Matches<XLCalculationRecord>(r => r.Kind == XLCalculationRecordKind.EngineDifference));
        }

        private static XLWorkbook CreateWorkbook()
        {
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[][]
            {
                new object[] { "Tree", "Height", "Age", "Yield", "Profit", "Height", "Formula", "Tree" },
                new object[] { "=Apple", ">10", null, null, null, "<16", true, "Banana" },
                new object[] { "=Pear" },
                new object[] { },
                new object[] { "Tree", "Height", "Age", "Yield", "Profit" },
                new object[] { "Apple", 18, 20, 14, 105 },
                new object[] { "Pear", 12, 12, 10, 96 },
                new object[] { "Cherry", 13, 14, 9, 105 },
                new object[] { "Apple", 14, 15, 10, 75 },
                new object[] { "Pear", 9, 8, 8, 77 },
                new object[] { "Apple", 8, 9, 6, 45 },
            });
            return wb;
        }
    }
}
