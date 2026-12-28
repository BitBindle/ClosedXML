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

        // The field is one cell with a label or a number.
        [Issue("337")]
        [TestCase("DSUM(A5:E11,E5,A1:A2)", 225)]
        [TestCase("DSUM(A5:E11,D5:E5,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DCOUNT(A5:E11,E5:E6,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DGET(A5:E11,INDIRECT(\"D5:E5\"),A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,(D5,E5),A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,J1,A1:A2)", XLError.IncompatibleValue)] // An error in a cell is not a label
        [TestCase("DMAX(A5:E11,J1,A1:A2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,1/0,A1:A2)", XLError.DivisionByZero)]
        // A text below a label that the database does not have is not a true condition.
        [TestCase("DSUM(A5:E11,\"Profit\",K1:K2)", 0)]
        [TestCase("DCOUNT(A5:E11,,K1:K2)", 0)]
        [TestCase("DCOUNT(A5:E11,,K1:L2)", 0)] // Each criterion of the row must match
        [TestCase("DCOUNT(A5:E11,,K1:L3)", 3)] // The next row selects the apples
        [TestCase("DAVERAGE(A5:E11,\"Profit\",K1:K2)", XLError.DivisionByZero)]
        [TestCase("DGET(A5:E11,\"Profit\",K1:K2)", XLError.IncompatibleValue)]
        [TestCase("DSUM(A5:E11,\"Profit\",G1:K2)", XLError.IncompatibleValue)] // The engine can't calculate a formula criterion
        public void Field_and_criterion_without_column(string formula, object expected)
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            ws.Cell("J1").FormulaA1 = "1/0";
            ws.Cell("K1").Value = "Animal";
            ws.Cell("K2").Value = "Dog";
            ws.Cell("L1").Value = "Tree";
            ws.Cell("L2").Value = "Apple";
            ws.Cell("L3").Value = "Apple";

            Assert.That(ws.Evaluate(formula), Is.EqualTo(XLCellValue.FromObject(expected)));

            // A formula without an array calculation has no implicit intersection for the field.
            ws.Cell("E20").FormulaA1 = formula;
            Assert.That(ws.Cell("E20").Value, Is.EqualTo(XLCellValue.FromObject(expected)));
        }

        // Excel 16.0 selects each record for 5 below the label 5. The repository DnaCalc gives the rule for the other values.
        [TestCase(5, 6)]
        [TestCase(double.Epsilon, 6)]
        [TestCase(0, 0)]
        [TestCase(true, 6)]
        [TestCase(false, 0)]
        [TestCase("TRUE", 6)]
        [TestCase("true", 6)]
        [TestCase("TRUE ", 0)]
        [TestCase("1", 0)]
        [TestCase(XLError.DivisionByZero, 0)]
        [Issue("339")]
        public void Constant_criterion_without_column_is_a_condition(object criterion, int expectedCount)
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            ws.Cell("K1").Value = 5;
            ws.Cell("K2").Value = XLCellValue.FromObject(criterion);
            Assert.That(ws.Evaluate("DCOUNT(A5:E11,,K1:K2)"), Is.EqualTo((XLCellValue)expectedCount));
        }

        [Test]
        [Issue("337")]
        public void Array_of_fields_gives_result_for_each_field()
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            Assert.That(ws.Evaluate("SUMPRODUCT(DSUM(A5:E11,{4,5},A1:A2))"), Is.EqualTo((XLCellValue)255));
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

            // The formula can give a logical value for another record. A constant text can't.
            ws.Cell("G2").FormulaA1 = "IF(B6>20,TRUE,\"no\")";
            records.Clear();
            wb.RecalculateAllFormulas(new List<IXLCell>(), records);
            Assert.That(ws.Cell("J1").Value, Is.EqualTo((XLCellValue)XLError.IncompatibleValue));
            Assert.That(records, Has.One.Matches<XLCalculationRecord>(r => r.Kind == XLCalculationRecordKind.EngineDifference));

            ws.Cell("G2").Value = "no";
            records.Clear();
            wb.RecalculateAllFormulas(new List<IXLCell>(), records);
            Assert.That(ws.Cell("J1").Value, Is.EqualTo((XLCellValue)0));
            Assert.That(records, Has.None.Matches<XLCalculationRecord>(r => r.Kind == XLCalculationRecordKind.EngineDifference));

            // A dynamic array formula gives the text.
            ws.Cell("G2").Value = Blank.Value;
            ws.Cell("G1").SetDynamicFormulaA1("{\"Unknown\";\"no\"}");
            records.Clear();
            wb.RecalculateAllFormulas(new List<IXLCell>(), records);
            Assert.That(ws.Cell("G2").Value, Is.EqualTo((XLCellValue)"no"));
            Assert.That(ws.Cell("J1").Value, Is.EqualTo((XLCellValue)XLError.IncompatibleValue));
            Assert.That(records, Has.One.Matches<XLCalculationRecord>(r => r.Kind == XLCalculationRecordKind.EngineDifference));
        }

        [Test]
        [Issue("339")]
        public void Empty_text_criterion_selects_the_records_with_a_text()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[][]
            {
                new object[] { "Name", "Count" },
                new object[] { "a", 1 },
                new object[] { string.Empty, 2 },
                new object[] { 5, 4 },
                new object[] { null, 8 },
            });
            ws.Cell("D1").Value = "Name";
            ws.Cell("D2").Value = string.Empty;
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)3));

            ws.Cell("D2").FormulaA1 = "\"\"";
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)3));

            // An empty label is not a label of a column. Then the number is a constant condition, as in a recorded result.
            ws.Cell("A1").Value = string.Empty;
            ws.Cell("D1").Value = string.Empty;
            ws.Cell("D2").Value = 5;
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)15));
            Assert.That(ws.Evaluate("DSUM(A1:B5,\"\",D1:D2)"), Is.EqualTo((XLCellValue)5));
            ws.Cell("A1").Value = "Name";
            ws.Cell("D1").Value = "Name";

            // A blank cell is not a condition.
            ws.Cell("D2").Value = Blank.Value;
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)15));

            // Below an unknown label, the empty text is a constant condition that is not true.
            ws.Cell("D1").Value = "Unknown";
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)15));
            ws.Cell("D2").Value = string.Empty;
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)0));

            // The formula can have a different result for another record.
            ws.Cell("D2").FormulaA1 = "\"\"";
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)XLError.IncompatibleValue));
            ws.Cell("D1").Value = string.Empty;
            Assert.That(ws.Evaluate("DSUM(A1:B5,2,D1:D2)"), Is.EqualTo((XLCellValue)XLError.IncompatibleValue));
        }

        [TestCase("TRUE", true)]
        [TestCase("no", true)]
        [TestCase(true, false)]
        [TestCase(1, false)]
        [Issue("339")]
        public void Text_as_a_condition_depends_on_the_language(object criterion, bool dependsOnLanguage)
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            ws.Cell("K1").Value = "Unknown";
            ws.Cell("K2").Value = XLCellValue.FromObject(criterion);
            ws.Cell("G2").Value = Blank.Value;
            ws.Cell("J1").FormulaA1 = "DCOUNT(A5:E11,2,K1:K2)";

            var records = new List<XLCalculationRecord>();
            wb.RecalculateAllFormulas(new List<IXLCell>(), records);
            Assert.That(records.Exists(r => r.Kind == XLCalculationRecordKind.LocaleOperation), Is.EqualTo(dependsOnLanguage));
        }

        [Test]
        public void Field_of_two_cells_gives_one_error_in_dynamic_array_formula()
        {
            using var wb = CreateWorkbook();
            var ws = wb.Worksheet(1);
            ws.Cell("J1").SetDynamicFormulaA1("DSUM(A5:E11,D5:E5,A1:A2)");
            ws.RecalculateAllFormulas();
            Assert.That(ws.Cell("J1").Value, Is.EqualTo((XLCellValue)XLError.IncompatibleValue));
            Assert.That(ws.Cell("K1").Value.IsBlank);
        }

        private static XLWorkbook CreateWorkbook()
        {
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[][]
            {
                new object[] { "Tree", "Height", "Age", "Yield", "Profit", "Height", "Formula", "Tree" },
                new object[] { "=Apple", ">10", null, null, null, "<16", null, "Banana" },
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
            ws.Cell("G2").FormulaA1 = "B6>10";
            return wb;
        }
    }
}
