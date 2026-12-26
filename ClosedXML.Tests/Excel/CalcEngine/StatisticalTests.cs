// Keep this file CodeMaid organised and cleaned
using ClosedXML.Excel;
using NUnit.Framework;
using System;
using System.Linq;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    public class StatisticalTests
    {
        private const double tolerance = 1e-6;
        private XLWorkbook workbook;

        [Test]
        public void AveDev()
        {
            // Example from specification
            Assert.AreEqual(1.020408163, (double)XLWorkbook.EvaluateExpr("AVEDEV(4,5,6,7,5,4,3)"), tolerance);

            // Non-numbers in array and reference are skipped
            Assert.AreEqual(1, XLWorkbook.EvaluateExpr("AVEDEV({1, TRUE, \"5\", 3})"));
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 2;
            ws.Cell("A2").Value = "text";
            ws.Cell("A4").Value = 6;
            Assert.AreEqual(2, ws.Evaluate("AVEDEV(A1:A4)"));

            // No number
            Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("AVEDEV(A2:A3)"));

            AssertScalarToNumberConversion("AVEDEV", 0.5);
            AssertAnyErrorIsPropagated("AVEDEV");
        }

        [Test]
        public void Average()
        {
            double value;
            value = (double)workbook.Evaluate("AVERAGE(-27.5,93.93,64.51,-70.56)");
            Assert.AreEqual(15.095, value, tolerance);

            var ws = workbook.Worksheets.First();
            value = (double)ws.Evaluate("AVERAGE(G3:G45)");
            Assert.AreEqual(49.3255814, value, tolerance);

            // Column D contains only strings - no average, because non-number types are skipped
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("AVERAGE(D3:D45)"));

            // Non-numbers in array are skipped instead of being converted
            Assert.AreEqual(-1, ws.Evaluate("AVERAGE({FALSE, TRUE, \"1\", \"0 0/2\", -1})"));

            // Blank value in references are skipped
            ws.Cell("Z1").Value = Blank.Value;
            Assert.AreEqual(1, ws.Evaluate("AVERAGE(Z1,1)"));

            AssertScalarToNumberConversion("AVERAGE", 0.5);
            AssertAnyErrorIsPropagated("AVERAGE");
        }

        [Test]
        public void AverageA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Examples from specification
            ws.Cell("E1").Value = Blank.Value;
            Assert.AreEqual(10, ws.Evaluate("AVERAGEA(10, E1)"));
            ws.Cell("E2").Value = true;
            Assert.AreEqual(5.5, ws.Evaluate("AVERAGEA(10, E2)"));
            ws.Cell("E3").Value = false;
            Assert.AreEqual(5, ws.Evaluate("AVERAGEA(10, E3)"));

            // Make sure multiple values not in an array work as intended
            Assert.AreEqual(15.095, (double)workbook.Evaluate("AVERAGEA(-27.5,93.93,64.51,-70.56)"), tolerance);

            // Array logical arguments are ignored
            Assert.AreEqual(2, workbook.Evaluate("AVERAGEA({2,TRUE,TRUE,FALSE,FALSE})"));

            // Array text arguments are counted as zero (4+2+0+0)/4
            Assert.AreEqual(1.5, workbook.Evaluate("AVERAGEA({4, 2, \"hello\", \"10\" })"));

            // Reference argument only counts logical as 0/1, text as 0 and ignores blanks.
            ws.Cell("Z1").Value = Blank.Value; // Not counted
            ws.Cell("Z2").Value = true; // 1
            ws.Cell("Z3").Value = "100"; // 0
            ws.Cell("Z4").Value = "hello"; // 0
            ws.Cell("Z5").Value = 0; // 0
            ws.Cell("Z6").Value = 4; // 4
            Assert.AreEqual(1, (double)ws.Evaluate("AVERAGEA(Z1:Z6)"));

            AssertScalarToNumberConversion("AVERAGEA", 0.5);
            AssertAnyErrorIsPropagated("AVERAGEA");
        }

        [TestCase(6, 10, 0.5, 0.205078125)]
        [TestCase(4, 20, 0.2, 0.2181994)] // p different than 0.5
        [TestCase(0, 5, 0.2, 0.32768)] // 0 out of 5 successes
        [TestCase(0, 0, 0.2, 1)] // 0 out of 0 successes
        [TestCase(1, 1, 0, 0)]
        [TestCase(1, 1, 1, 1)]
        [TestCase(2, 4, 0.5, 0.375)]
        [TestCase(2.9, 4.9, 0.5, 0.375)] // Attempts are floored
        public void BinomDist_calculates_non_cumulative_binomial_distribution(double k, double n, double p, double expected)
        {
            var kString = k.ToInvariantString();
            var nString = n.ToInvariantString();
            var pString = p.ToInvariantString();
            var result = (double)XLWorkbook.EvaluateExpr($"BINOMDIST({kString}, {nString}, {pString}, FALSE)");
            Assert.AreEqual(expected, result, tolerance);
        }

        [TestCase(6, 10, 0.5, 0.828125)]
        [TestCase(2, 7, 0.3, 0.6470695)]
        [TestCase(0, 7, 0.3, 0.0823543)]
        [TestCase(0, 0, 0.3, 1)]
        [TestCase(0, 0, 1, 1)]
        [TestCase(2, 4, 0.5, 0.6875)]
        [TestCase(2.9, 4.9, 0.5, 0.6875)] // Values are floored
        public void BinomDist_calculates_cumulative_binomial_distribution(double k, double n, double p, double expected)
        {
            var kString = k.ToInvariantString();
            var nString = n.ToInvariantString();
            var pString = p.ToInvariantString();
            var result = (double)XLWorkbook.EvaluateExpr($"BINOMDIST({kString}, {nString}, {pString}, TRUE)");
            Assert.AreEqual(expected, result, tolerance);
        }

        [TestCase(5, 4, 0.5)] // Five successes out of 4 attempts
        [TestCase(-1, 4, 0.5)] // Negative successes
        [TestCase(0, -1, 0.5)] // Negative attempts
        [TestCase(2, 4, -0.1)] // p < 0
        [TestCase(2, 4, 1.1)] // p > 1
        [TestCase(1E+300, 2E+300, 0.5)] // Too large values
        public void BinomDist_returns_num_error_on_invalid_calculations(double k, double n, double p)
        {
            var kString = k.ToInvariantString();
            var nString = n.ToInvariantString();
            var pString = p.ToInvariantString();
            var result = XLWorkbook.EvaluateExpr($"BINOMDIST({kString}, {nString}, {pString}, FALSE)");
            Assert.AreEqual(XLError.NumberInvalid, result);
        }

        [Test]
        public void Count()
        {
            var ws = workbook.Worksheets.First();
            XLCellValue value;
            value = ws.Evaluate("COUNT(D3:D45)");
            Assert.AreEqual(0, value);

            value = ws.Evaluate("COUNT(G3:G45)");
            Assert.AreEqual(43, value);

            value = ws.Evaluate("COUNT(G:G)");
            Assert.AreEqual(43, value);

            value = workbook.Evaluate("COUNT(Data!G:G)");
            Assert.AreEqual(43, value);

            // Scalar blank, logical and text is counted as numbers
            Assert.AreEqual(4, ws.Evaluate("COUNT(IF(TRUE,,),TRUE, FALSE, \"1\")"));

            // Non-number values in arrays are not counted as numbers.
            Assert.AreEqual(0, ws.Evaluate("COUNT({TRUE,FALSE,\"1\"})"));

            // Text is not counted as number.
            Assert.AreEqual(0, ws.Evaluate("COUNT(\"Hello\")"));

            // Blank cells are not counted as numbers
            ws.Cell("Z1").Value = Blank.Value;
            Assert.AreEqual(0, ws.Evaluate("COUNT(Z1)"));

            // Scalar errors are not propagated
            Assert.AreEqual(1, ws.Evaluate("COUNT(1, #NULL!)"));

            // Array errors are not propagated
            Assert.AreEqual(1, ws.Evaluate("COUNT({1, #NULL!})"));

            // Reference errors are not propagated
            ws.Cell("Z1").Value = XLError.NullValue;
            Assert.AreEqual(0, ws.Evaluate("COUNT(Z1)"));
        }

        [Test]
        public void CountA()
        {
            var ws = workbook.Worksheets.First();
            var value = ws.Evaluate("COUNTA(D3:D45)");
            Assert.AreEqual(43, value);

            value = ws.Evaluate("COUNTA(G3:G45)");
            Assert.AreEqual(43, value);

            value = ws.Evaluate("COUNTA(G:G)");
            Assert.AreEqual(44, value);

            value = workbook.Evaluate("COUNTA(Data!G:G)");
            Assert.AreEqual(44, value);
        }

        [Test]
        public void CountA_counts_non_blank_values()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = Blank.Value;
            ws.Cell("A2").Value = 39790;
            ws.Cell("A3").Value = 0;
            ws.Cell("A4").Value = 22.24;
            ws.Cell("A5").Value = "Text";
            ws.Cell("A6").Value = false;
            ws.Cell("A7").Value = true;
            ws.Cell("A8").Value = XLError.DivisionByZero;
            ws.Cell("A9").FormulaA1 = "COUNTA(A1:B8)";
            Assert.AreEqual(7, ws.Cell("A9").Value);
        }

        [Test]
        public void CountA_on_examples_from_spec()
        {
            Assert.AreEqual(5, XLWorkbook.EvaluateExpr("COUNTA(1,2,3,4,5)"));
            Assert.AreEqual(5, XLWorkbook.EvaluateExpr("COUNTA(1,2,3,4,5)"));
            Assert.AreEqual(7, XLWorkbook.EvaluateExpr("COUNTA({1,2,3,4,5},6,\"7\")"));

            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("E2").Value = true;
            Assert.AreEqual(1, ws.Evaluate("COUNTA(10, E1)"));
            Assert.AreEqual(2, ws.Evaluate("COUNTA(10, E2)"));
        }

        [TestCase("COUNTA({\"a\",TRUE,\"\",#N/A,5})", 5)]
        [TestCase("COUNTA(FILTER(A1:A3,{1;1;0}))", 2)]
        public void CountA_counts_each_item_of_array(string formula, int expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A2").Value = "text";
            Assert.AreEqual(expected, ws.Evaluate(formula));
        }

        [Test]
        public void CountA_accepts_union_references()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A2").Value = 7;
            ws.Cell("B5").Value = false;
            Assert.AreEqual(2, ws.Evaluate("COUNTA((A1:A4,B4:B7))"));
        }

        [Test]
        public void CountA_doesnt_count_single_blank_cell_reference()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            Assert.AreEqual(0, ws.Evaluate("COUNTA(A1)"));
        }

        [Test]
        public void CountA_counts_blank_argument()
        {
            Assert.AreEqual(1, XLWorkbook.EvaluateExpr("COUNTA(IF(TRUE,,))"));
        }

        [Test]
        public void CountA_counts_error_arguments()
        {
            Assert.AreEqual(7, XLWorkbook.EvaluateExpr("COUNTA(#NULL!, #DIV/0!, #VALUE!, #REF!, #NAME?, #NUM!, #N/A)"));
        }

        [Test]
        public void CountA_counts_empty_string()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = string.Empty;
            Assert.AreEqual(2, ws.Evaluate("COUNTA(A1, \"\")"));
        }

        [Test]
        public void CountBlank()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = Blank.Value;
            ws.Cell("A2").Value = 0;
            ws.Cell("A3").Value = 1;
            ws.Cell("A4").Value = false;
            ws.Cell("A5").Value = true;
            ws.Cell("A6").Value = "";
            ws.Cell("A7").Value = "Text";
            ws.Cell("A8").Value = XLError.DivisionByZero;

            // Blank and empty text value is counted as blank
            Assert.AreEqual(1, ws.Evaluate("COUNTBLANK(A1)"));
            Assert.AreEqual(string.Empty, ws.Cell("A6").Value);
            Assert.AreEqual(1, ws.Evaluate("COUNTBLANK(A6)"));

            // Anything else isn't counted as blank
            Assert.AreEqual(2, ws.Evaluate("COUNTBLANK(A1:A8)"));

            Assert.AreEqual(17179869178d, ws.Evaluate("COUNTBLANK(A:XFD)"));

            // Check that all others argument types. The Excel grammar doesn't allow that,
            // so use IF workaround for that.
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("COUNTBLANK(IF(TRUE,))")); // Blank
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("COUNTBLANK(IF(TRUE,FALSE))")); // Logical
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("COUNTBLANK(IF(TRUE,1))")); // Number
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("COUNTBLANK(IF(TRUE,\"\"))")); // Text
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("COUNTBLANK(IF(TRUE,#DIV/0!))")); // Error
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("COUNTBLANK(IF(TRUE,{1}))")); // Array
        }

        [Test]
        public void CountIf()
        {
            var ws = workbook.Worksheets.First();
            XLCellValue value;
            value = ws.Evaluate(@"=COUNTIF(D3:D45,""Central"")");
            Assert.AreEqual(24, value);

            value = ws.Evaluate(@"=COUNTIF(D:D,""Central"")");
            Assert.AreEqual(24, value);

            value = workbook.Evaluate(@"=COUNTIF(Data!D:D,""Central"")");
            Assert.AreEqual(24, value);
        }

        [TestCase(@"=COUNTIF(Data!E:E, ""J*"")", 13)]
        [TestCase(@"=COUNTIF(Data!E:E, ""*i*"")", 21)]
        [TestCase(@"=COUNTIF(Data!E:E, ""*in*"")", 9)]
        [TestCase(@"=COUNTIF(Data!E:E, ""*i*l"")", 9)]
        [TestCase(@"=COUNTIF(Data!E:E, ""*i?e*"")", 9)]
        [TestCase(@"=COUNTIF(Data!E:E, ""*o??s*"")", 10)]
        [TestCase(@"=COUNTIF(Data!X1:X1000, """")", 1000)]
        [TestCase(@"=COUNTIF(Data!E1:E44, """")", 1)]
        public void CountIf_ConditionWithWildcards(string formula, int expectedResult)
        {
            var ws = workbook.Worksheets.First();

            var value = ws.Evaluate(formula);
            Assert.AreEqual(expectedResult, value);
        }

        [TestCase(@"=COUNTIF(A1:A10, 1)", 1)]
        [TestCase(@"=COUNTIF(A1:A10, 2.0)", 1)]
        [TestCase(@"=COUNTIF(A1:A10, ""3"")", 2)]
        [TestCase(@"=COUNTIF(A1:A10, 3)", 2)]
        [TestCase(@"=COUNTIF(A1:A10, 43831)", 1)]
        [TestCase(@"=COUNTIF(A1:A10, DATE(2020, 1, 1))", 1)]
        [TestCase(@"=COUNTIF(A1:A10, TRUE)", 1)]
        public void CountIf_MixedData(string formula, int expected)
        {
            // We follow to Excel's convention.
            // Excel treats 1 and TRUE as unequal, but 3 and "3" as equal
            // LibreOffice Calc handles some SUMIF and COUNTIF differently, e.g. it treats 1 and TRUE as equal, but 3 and "3" differently
            var ws = workbook.Worksheet("MixedData");
            Assert.AreEqual(expected, ws.Evaluate(formula));
        }

        [TestCase("x", @"=COUNTIF(A1:A1, ""?"")", 1)]
        [TestCase("x", @"=COUNTIF(A1:A1, ""~?"")", 0)]
        [TestCase("?", @"=COUNTIF(A1:A1, ""~?"")", 1)]
        [TestCase("~?", @"=COUNTIF(A1:A1, ""~?"")", 0)]
        [TestCase("~?", @"=COUNTIF(A1:A1, ""~~~?"")", 1)]
        [TestCase("?", @"=COUNTIF(A1:A1, ""~~?"")", 0)]
        [TestCase("~?", @"=COUNTIF(A1:A1, ""~~?"")", 1)]
        [TestCase("~x", @"=COUNTIF(A1:A1, ""~~?"")", 1)]
        [TestCase("*", @"=COUNTIF(A1:A1, ""~*"")", 1)]
        [TestCase("~*", @"=COUNTIF(A1:A1, ""~*"")", 0)]
        [TestCase("~*", @"=COUNTIF(A1:A1, ""~~~*"")", 1)]
        [TestCase("*", @"=COUNTIF(A1:A1, ""~~*"")", 0)]
        [TestCase("~*", @"=COUNTIF(A1:A1, ""~~*"")", 1)]
        [TestCase("~x", @"=COUNTIF(A1:A1, ""~~*"")", 1)]
        [TestCase("~xyz", @"=COUNTIF(A1:A1, ""~~*"")", 1)]
        public void CountIf_MoreWildcards(string cellContent, string formula, int expectedResult)
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.Cell(1, 1).Value = cellContent;

                Assert.AreEqual(expectedResult, (double)ws.Evaluate(formula));
            }
        }

        [TestCase("=COUNTIFS(B1:D1, \"=Yes\")", 1)]
        [TestCase("=COUNTIFS(B1:B4, \"=Yes\", C1:C4, \"=Yes\")", 2)]
        [TestCase("=COUNTIFS(B4:D4, \"=Yes\", B2:D2, \"=Yes\")", 1)]
        public void CountIfs_ReferenceExample1FromExcelDocumentations(
            string formula,
            int expectedOutcome)
        {
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet("Sheet1");

                ws.Cell(1, 1).Value = "Davidoski";
                ws.Cell(1, 2).Value = "Yes";
                ws.Cell(1, 3).Value = "No";
                ws.Cell(1, 4).Value = "No";

                ws.Cell(2, 1).Value = "Burke";
                ws.Cell(2, 2).Value = "Yes";
                ws.Cell(2, 3).Value = "Yes";
                ws.Cell(2, 4).Value = "No";

                ws.Cell(3, 1).Value = "Sundaram";
                ws.Cell(3, 2).Value = "Yes";
                ws.Cell(3, 3).Value = "Yes";
                ws.Cell(3, 4).Value = "Yes";

                ws.Cell(4, 1).Value = "Levitan";
                ws.Cell(4, 2).Value = "No";
                ws.Cell(4, 3).Value = "Yes";
                ws.Cell(4, 4).Value = "Yes";

                Assert.AreEqual(expectedOutcome, ws.Evaluate(formula));
            }
        }

        [Test]
        public void CountIfs_SingleCondition()
        {
            var ws = workbook.Worksheets.First();
            XLCellValue value;
            value = ws.Evaluate(@"=COUNTIFS(D3:D45,""Central"")");
            Assert.AreEqual(24, value);

            value = ws.Evaluate(@"=COUNTIFS(D:D,""Central"")");
            Assert.AreEqual(24, value);

            value = workbook.Evaluate(@"=COUNTIFS(Data!D:D,""Central"")");
            Assert.AreEqual(24, value);
        }

        [TestCase(@"=COUNTIFS(Data!E:E, ""J*"")", 13)]
        [TestCase(@"=COUNTIFS(Data!E:E, ""*i*"")", 21)]
        [TestCase(@"=COUNTIFS(Data!E:E, ""*in*"")", 9)]
        [TestCase(@"=COUNTIFS(Data!E:E, ""*i*l"")", 9)]
        [TestCase(@"=COUNTIFS(Data!E:E, ""*i?e*"")", 9)]
        [TestCase(@"=COUNTIFS(Data!E:E, ""*o??s*"")", 10)]
        [TestCase(@"=COUNTIFS(Data!X1:X1000, """")", 1000)]
        [TestCase(@"=COUNTIFS(Data!E1:E44, """")", 1)]
        public void CountIfs_SingleConditionWithWildcards(string formula, int expectedResult)
        {
            var ws = workbook.Worksheets.First();

            var value = ws.Evaluate(formula);
            Assert.AreEqual(expectedResult, value);
        }

        [TestCase("COUNTIFS(H1:I3, 1, D1:F2, 2)")]
        [TestCase("COUNTIFS(A:B, \"A*\", C:C, \">2\")")]
        public void CountIfs_returns_error_when_areas_dimensions_are_different(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate(formula));
        }

        [OneTimeTearDown]
        public void Dispose()
        {
            workbook.Dispose();
        }

        [TestCase("H3:H45", ExpectedResult = 7.51126069234216)]
        [TestCase("H:H", ExpectedResult = 7.51126069234216)]
        [TestCase("Data!H:H", ExpectedResult = 7.51126069234216)]
        [TestCase("H3:H10", ExpectedResult = 5.26214814727941)]
        [TestCase("H3:H20", ExpectedResult = 7.01281435054797)]
        [TestCase("H3:H30", ExpectedResult = 7.00137389296182)]
        [TestCase("H3:H3", ExpectedResult = 1.99)]
        [TestCase("H10:H20", ExpectedResult = 8.37855107505682)]
        [TestCase("H15:H20", ExpectedResult = 15.8927310267677)]
        [TestCase("H20:H30", ExpectedResult = 7.14321227391814)]
        [DefaultFloatingPointTolerance(1e-12)]
        public double Geomean_calculation(string sourceValue)
        {
            return (double)workbook.Worksheets.First().Evaluate($"GEOMEAN({sourceValue})");
        }

        [TestCase("D3:D45", ExpectedResult = XLError.NumberInvalid)]
        [TestCase("-1, 0, 3", ExpectedResult = XLError.NumberInvalid)]
        [TestCase("0", ExpectedResult = XLError.NumberInvalid)]
        public XLError Geomean_IncorrectCases(string sourceValue)
        {
            var ws = workbook.Worksheets.First();

            return (XLError)ws.Evaluate($"GEOMEAN({sourceValue})");
        }

        [Test]
        [DefaultFloatingPointTolerance(1e-8)]
        public void Geomean()
        {
            // Example from the specification
            Assert.AreEqual(5.4444547024966, (double)XLWorkbook.EvaluateExpr("GEOMEAN(10.5,5.3,2.9)"));
            Assert.AreEqual(6.6337805880630, (double)XLWorkbook.EvaluateExpr("GEOMEAN(10.5,{5.3,2.9},\"12\")"));

            // GEOMEAN isn't limited by double scale, i.e. it doesn't use naive algorithm for large number.
            Assert.AreEqual(1.0000000000000231E+307d, (double)XLWorkbook.EvaluateExpr("GEOMEAN(1E+307, 1E+307)"));

            // Scalar blank is counted as a 0
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("GEOMEAN(IF(TRUE,), 1)"));

            // Scalar logical and text is converted to numbers
            Assert.AreEqual(2.236067977, (double)XLWorkbook.EvaluateExpr("GEOMEAN(TRUE, \"5\")"));

            // Non-number values in arrays are ignored.
            Assert.AreEqual(5.916079783, (double)XLWorkbook.EvaluateExpr("GEOMEAN({TRUE, FALSE, \"1\", 7}, 5)"));

            // Scalar non-number text causes an error due to conversion.
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("GEOMEAN(\"Hello\", 5)"));

            // Reference non-number arguments are ignored
            var ws = workbook.Worksheets.First();
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = "1";
            ws.Cell("Z3").Value = "hello";
            ws.Cell("Z4").Value = false;
            ws.Cell("Z5").Value = true;
            ws.Cell("Z6").Value = 5;
            Assert.AreEqual(5, (double)ws.Evaluate("GEOMEAN(Z1:Z6)"));

            AssertAnyErrorIsPropagated("GEOMEAN");
        }

        [SetUp]
        public void Init()
        {
            // Make sure tests run on a deterministic culture
            System.Threading.Thread.CurrentThread.CurrentCulture = new System.Globalization.CultureInfo("en-US");
            workbook = SetupWorkbook();
        }

        [TestCase(@"H3:H45", ExpectedResult = 94145.5271162791)]
        [TestCase(@"H:H", ExpectedResult = 94145.5271162791)]
        [TestCase(@"Data!H:H", ExpectedResult = 94145.5271162791)]
        [TestCase(@"H3:H10", ExpectedResult = 411.5)]
        [TestCase(@"H3:H20", ExpectedResult = 13604.2067611111)]
        [TestCase(@"H3:H30", ExpectedResult = 14231.0694)]
        [TestCase(@"H3:H3", ExpectedResult = 0)]
        [TestCase(@"H10:H20", ExpectedResult = 12713.7600909091)]
        [TestCase(@"H15:H20", ExpectedResult = 10827.2200833333)]
        [TestCase(@"H20:H30", ExpectedResult = 477.132272727273)]
        [DefaultFloatingPointTolerance(1e-10)]
        public double DevSq(string sourceValue)
        {
            return (double)workbook.Worksheets.First().Evaluate($"DEVSQ({sourceValue})");
        }

        [TestCase("D3:D45", ExpectedResult = XLError.NumberInvalid)]
        public XLError Devsq_IncorrectCases(string sourceValue)
        {
            var ws = workbook.Worksheets.First();

            return (XLError)ws.Evaluate($"DEVSQ({sourceValue})");
        }

        [Test]
        [DefaultFloatingPointTolerance(1e-10)]
        public void Devsq_is_calculated_from_numbers()
        {
            Assert.AreEqual(6.90666666666666, (double)XLWorkbook.EvaluateExpr("DEVSQ(5.6, 8.2, 9.2)"));
            Assert.AreEqual(6.90666666666666, (double)XLWorkbook.EvaluateExpr("DEVSQ({ 5.6, 8.2, 9.2})"));

            // Array logical arguments are ignored
            Assert.AreEqual(0, workbook.Evaluate("DEVSQ({2,TRUE,TRUE,FALSE,FALSE})"));
            Assert.AreEqual(2.8, (double)workbook.Evaluate("DEVSQ({2, 1, 1, 0, 0})"));

            // Array text arguments are ignored
            Assert.AreEqual(2, workbook.Evaluate("DEVSQ({4, 2, \"hello\", \"10\" })"));

            // Non-numerical reference values are ignored.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = Blank.Value; // Ignored
            ws.Cell("A2").Value = true; // Ignored
            ws.Cell("A3").Value = "100"; // Ignored
            ws.Cell("A4").Value = "hello"; // Ignored
            ws.Cell("A5").Value = 2; // Included
            ws.Cell("A6").Value = 4; // Included
            Assert.AreEqual(2, ws.Evaluate("DEVSQ(A1:A6)"));

            AssertScalarToNumberConversion("DEVSQ", 0.5);
            AssertAnyErrorIsPropagated("DEVSQ");
        }

        [TestCase(0, ExpectedResult = 0)]
        [TestCase(0.2, ExpectedResult = 0.202732554054082)]
        [TestCase(0.25, ExpectedResult = 0.255412811882995)]
        [TestCase(0.3296001056, ExpectedResult = 0.342379555936801)]
        [TestCase(-0.36, ExpectedResult = -0.37688590118819)]
        [TestCase(-0.000003, ExpectedResult = -0.00000299999999998981)]
        [TestCase(-0.063453535345348, ExpectedResult = -0.0635389037459617)]
        [TestCase(0.559015883901589171354964, ExpectedResult = 0.631400600322212)]
        [TestCase(0.2691496, ExpectedResult = 0.275946780611959)]
        [TestCase(-0.10674142, ExpectedResult = -0.107149608461448)]
        [DefaultFloatingPointTolerance(1e-12)]
        public double Fisher(double sourceValue)
        {
            return (double)XLWorkbook.EvaluateExpr($"FISHER({sourceValue})");
        }

        [TestCase("\"asdf\"", ExpectedResult = XLError.IncompatibleValue)]
        [TestCase("5", ExpectedResult = XLError.NumberInvalid)]
        [TestCase("-1", ExpectedResult = XLError.NumberInvalid)]
        [TestCase("1", ExpectedResult = XLError.NumberInvalid)]
        public XLError Fisher_IncorrectCases(string sourceValue)
        {
            return (XLError)XLWorkbook.EvaluateExpr($"FISHER({sourceValue})");
        }

        [Test]
        public void Max()
        {
            var ws = workbook.Worksheets.First();
            XLCellValue value;
            value = ws.Evaluate(@"=MAX(D3:D45)");
            Assert.AreEqual(0, value);

            value = ws.Evaluate(@"=MAX(G3:G45)");
            Assert.AreEqual(96, value);

            value = ws.Evaluate(@"=MAX(G:G)");
            Assert.AreEqual(96, value);

            value = workbook.Evaluate(@"=MAX(Data!G:G)");
            Assert.AreEqual(96, value);

            // Although in most cases blank cells are considered 0, MAX just ignores them.
            value = workbook.Evaluate(@"MAX(-10, Data!X:Z)");
            Assert.AreEqual(-10, value);

            // Arrays - numbers are used
            value = workbook.Evaluate(@"MAX(-10, { -6, -5, 7 })");
            Assert.AreEqual(7, value);

            // Arrays - non-number and non-error values are skipped.
            value = workbook.Evaluate(@"MAX(-10, { TRUE, FALSE, ""100"" })");
            Assert.AreEqual(-10, value);

            // Reference argument ignores everything but number.
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = true;
            ws.Cell("Z3").Value = "100";
            ws.Cell("Z4").Value = "hello";
            ws.Cell("Z5").Value = -4;
            Assert.AreEqual(-4, ws.Evaluate("MAX(Z1:Z5)"));

            AssertScalarToNumberConversion("MAX", 1);
            AssertAnyErrorIsPropagated("MAX");
        }

        [Test]
        public void MaxA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Examples from specification
            Assert.AreEqual(12.6, ws.Evaluate("MAXA(10.4,-3.5,12.6)"));
            Assert.AreEqual(12.6, ws.Evaluate("MAXA(10.4,{-3.5,12.6})"));
            Assert.AreEqual(0, ws.Evaluate("MAXA({\"ABC\",TRUE})"));
            ws.Cell("B3").Value = Blank.Value;
            Assert.AreEqual(-10, ws.Evaluate("MAX(-10,-12,-15,B3)"));
            ws.Cell("B3").Value = 0;
            Assert.AreEqual(0, ws.Evaluate("MAXA(-10,-12,-15,B3)"));

            // Array logical arguments are ignored
            Assert.AreEqual(-2, workbook.Evaluate("MAXA({-2, TRUE, TRUE, FALSE, FALSE})"));

            // Array text arguments are ignored
            Assert.AreEqual(-2, workbook.Evaluate("MAXA({-4, -2, \"hello\", \"10\" })"));

            // Reference argument only counts logical as 0/1, text as 0 and ignores blanks.
            ws.Cell("A1").Value = Blank.Value;
            ws.Cell("A2").Value = true;
            ws.Cell("A3").Value = "100";
            ws.Cell("A4").Value = "hello";
            ws.Cell("A5").Value = -4;
            Assert.AreEqual(1, ws.Evaluate("MAXA(A1:A5)"));
            Assert.AreEqual(0, ws.Evaluate("MAXA(A3:A5)"));

            AssertScalarToNumberConversion("MAXA", 1);
            AssertAnyErrorIsPropagated("MAXA");
        }

        [Test]
        public void Median_with_area_without_numeric_values_returns_error()
        {
            var ws = workbook.Worksheets.First();

            // Column D contains names of regions
            Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("MEDIAN(D3:D45)"));
        }

        [Test]
        public void Median_EvenCountOfCellRange_ReturnsAverageOfTwoElementsInMiddleOfSortedList()
        {
            //Arrange
            var ws = workbook.Worksheets.First();

            //Act
            var value = (double)ws.Evaluate("MEDIAN(I3:I10)");

            //Assert
            Assert.AreEqual(244.225, value, tolerance);
        }

        [Test]
        public void Median_EvenCountOfManualNumbers_ReturnsAverageOfTwoElementsInMiddleOfSortedList()
        {
            //Act
            var value = (double)workbook.Evaluate("MEDIAN(-27.5,93.93,64.51,-70.56)");

            //Assert
            Assert.AreEqual(18.505, value, tolerance);
        }

        [Test]
        public void Median_OddCountOfCellRange_ReturnsElementInMiddleOfSortedList()
        {
            //Arrange
            var ws = workbook.Worksheets.First();

            //Act
            var value = (double)ws.Evaluate("MEDIAN(I3:I11)");

            //Assert
            Assert.AreEqual(189.05, value, tolerance);
        }

        [Test]
        public void Median_OddCountOfManualNumbers_ReturnsElementInMiddleOfSortedList()
        {
            //Act
            var value = (double)workbook.Evaluate("MEDIAN(-27.5,93.93,64.51,-70.56,101.65)");

            //Assert
            Assert.AreEqual(64.51, value, tolerance);
        }

        [Test]
        public void Median_uses_only_numbers()
        {
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Examples from specification
            Assert.AreEqual(15, ws.Evaluate("MEDIAN(10, 20)"));
            Assert.AreEqual(-1.05, (double)ws.Evaluate("MEDIAN(-3.5, 1.4, 6.9, -4.5)"), 1e-15);
            Assert.AreEqual(-1.05, (double)ws.Evaluate("MEDIAN({ -3.5,1.4,6.9},-4.5)"), 1e-15);

            // The difference of the numbers is infinite, but the mean is not.
            Assert.AreEqual(0, ws.Evaluate("MEDIAN(-1.7E308,1.7E308)"));

            // Reference with no value will return error
            ws.Cell("A1").Value = Blank.Value;
            Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("MEDIAN(A1)"));

            // Array non-number values are ignored
            Assert.AreEqual(7, ws.Evaluate("MEDIAN({7, TRUE,FALSE,\"1\"})"));

            // Only numbers are used from reference, rest is ignored
            ws.Cell("A1").Value = Blank.Value;
            ws.Cell("A2").Value = true;
            ws.Cell("A3").Value = "100";
            ws.Cell("A4").Value = "hello";
            ws.Cell("A5").Value = 0;
            ws.Cell("A6").Value = 4;
            ws.Cell("A7").Value = 5;
            Assert.AreEqual(4, ws.Evaluate("MEDIAN(A1:A7)"));

            AssertScalarToNumberConversion("MEDIAN", 0.5);
            AssertAnyErrorIsPropagated("MEDIAN");
        }

        [TestCase(1.2217839423746564E+207, -5.083584578054778E+206, 3.567127422845894E+206)]
        [TestCase(1.576267863069383E-99, -2.8466908903248613E-100, 6.457993870184483E-100)]
        [TestCase(3.892160808879416E+40, -2.269135251360029E+40, 8.115127787596939E+39)]
        [TestCase(1.2573684866287666E-204, -1.0599168324034372E-204, 9.872582711266459E-206)]
        [Issue("388")]
        public void Median_AddsHalfOfTheDifference(double number1, double number2, double expected)
        {
            // Recorded results of Excel in the repository DnaCalc/DnaCalc (MIT license).
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = number1;
            ws.Cell("B1").Value = number2;

            Assert.AreEqual(expected, ws.Evaluate("MEDIAN(A1,B1)"));
        }

        [Test]
        public void Min()
        {
            var ws = workbook.Worksheets.First();
            Assert.AreEqual(0, ws.Evaluate("MIN(D3:D45)"));
            Assert.AreEqual(2, ws.Evaluate("MIN(G3:G45)"));
            Assert.AreEqual(2, ws.Evaluate("MIN(G:G)"));
            Assert.AreEqual(2, workbook.Evaluate("MIN(Data!G:G)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(5, workbook.Evaluate("MIN({5, TRUE, FALSE, \"1\", \"hello\"})"));

            // Reference non-number arguments are ignored
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = "1";
            ws.Cell("Z3").Value = "hello";
            ws.Cell("Z4").Value = false;
            ws.Cell("Z5").Value = true;
            ws.Cell("Z6").Value = 5;
            Assert.AreEqual(5, ws.Evaluate("MIN(Z1:Z6)"));

            // If there is no value, return 0
            Assert.AreEqual(0, ws.Evaluate("MIN({\"hello\"})"));

            AssertScalarToNumberConversion("MIN", 0);
            AssertAnyErrorIsPropagated("MIN");
        }

        [Test]
        public void MinA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Examples from specification
            Assert.AreEqual(-3.5, ws.Evaluate("MINA(10.4, -3.5, 12.6)"));
            Assert.AreEqual(-3.5, ws.Evaluate("MINA(10.4, {-3.5, 12.6})"));
            Assert.AreEqual(0, ws.Evaluate("MINA({\"ABC\", TRUE})"));
            ws.Cell("B3").Value = Blank.Value;
            Assert.AreEqual(10, ws.Evaluate("MINA(10, 12, 15, B3)"));
            ws.Cell("B3").Value = "Text";
            Assert.AreEqual(0, ws.Evaluate("MINA(10, 12, 15, B3)"));

            // Blanks in references are ignored and when MINA doesn't have any values, it returns 0
            ws.Cell("A1").Value = Blank.Value;
            Assert.AreEqual(0, ws.Evaluate("MINA(A1)"));

            // Array logical arguments are ignored
            Assert.AreEqual(2, wb.Evaluate("MINA({2, TRUE, TRUE, FALSE, FALSE})"));

            // Array text arguments are ignored
            Assert.AreEqual(2, wb.Evaluate("MINA({4, 2, \"hello\", \"1\"})"));

            // Reference argument only counts logical as 0/1, text as 0 and ignores blanks.
            ws.Cell("A1").Value = Blank.Value; // Ignores
            ws.Cell("A2").Value = true; // Includes
            ws.Cell("A3").Value = "100"; // Considers 0
            ws.Cell("A4").Value = "hello"; // Considers 0
            ws.Cell("A5").Value = -4; // Included
            Assert.AreEqual(1, ws.Evaluate("MINA(A1:A2)"));
            Assert.AreEqual(0, ws.Evaluate("MINA(A1:A3)"));
            Assert.AreEqual(-4, ws.Evaluate("MINA(A1:A5)"));

            AssertScalarToNumberConversion("MINA", 0);
            AssertAnyErrorIsPropagated("MINA");
        }

        [Test]
        public void Mode()
        {
            // Example from specification
            Assert.AreEqual(4, XLWorkbook.EvaluateExpr("MODE(5.6,4,4,3,2,4)"));

            // The first value with the most occurrences
            Assert.AreEqual(3, XLWorkbook.EvaluateExpr("MODE(1,3,2,2,3)"));

            // No repeated value
            Assert.AreEqual(XLError.NoValueAvailable, XLWorkbook.EvaluateExpr("MODE(1,2,3)"));

            // Non-numbers in array and area are skipped
            Assert.AreEqual(2, XLWorkbook.EvaluateExpr("MODE({2, \"1\", TRUE, 2, \"1\", TRUE})"));
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 5;
            ws.Cell("A2").Value = "5";
            ws.Cell("A4").Value = 5;
            ws.Cell("B1").Value = "text";
            Assert.AreEqual(5, ws.Evaluate("MODE(A1:A4)"));

            // A single cell reference must be a number. Excel gives #VALUE! for MODE(B9,2,D7) with
            // B9=2 and D7 empty (cached value in Apache POI test file FormulaEvalTestData_Copy.xlsx).
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("MODE(1,B1,2,1)"));
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("MODE(1,A3,2,1)"));
            Assert.AreEqual(1, ws.Evaluate("MODE(1,A1,2,1)"));

            AssertAnyErrorIsPropagated("MODE");
        }

        [TestCase("POISSON(2, 5, TRUE)", 0.124652)] // Example from specification
        [TestCase("POISSON(2, 5, FALSE)", 0.084224)] // Example from specification
        [TestCase("POISSON(2.9, 5, FALSE)", 0.084224)] // x is truncated
        [TestCase("POISSON(0, 0, FALSE)", 1)]
        [TestCase("POISSON(3, 0, TRUE)", 1)]
        [TestCase("POISSON(1000, 1000, FALSE)", 0.012614611)] // e^-mean underflows
        [TestCase("POISSON(1000, 1000, TRUE)", 0.508409367)]
        public void Poisson(string formula, double expected)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expected, actual, tolerance);
        }

        [TestCase("POISSON(-1, 5, TRUE)", XLError.NumberInvalid)]
        [TestCase("POISSON(2, -1, TRUE)", XLError.NumberInvalid)]
        [TestCase("POISSON(\"x\", 5, TRUE)", XLError.IncompatibleValue)]
        [TestCase("POISSON(2, \"x\", TRUE)", XLError.IncompatibleValue)]
        [TestCase("POISSON(2, 5, \"x\")", XLError.IncompatibleValue)]
        public void Poisson_returns_error_on_invalid_arguments(string formula, XLError expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        [DefaultFloatingPointTolerance(tolerance)]
        public void StDev()
        {
            var ws = workbook.Worksheets.First();

            // Only non-convertible text in D column, thus less than 2 samples will return error
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("STDEV(D3:D45)"));

            // Calculate StDev from numeric values (reference contains only numbers)
            var value = (double)ws.Evaluate("STDEV(H3:H45)");
            Assert.AreEqual(47.34511769, value, tolerance);

            // Ignores text values in the H column and only uses numeric ones, same as reference with only number
            value = (double)ws.Evaluate("STDEV(H:H)");
            Assert.AreEqual(47.34511769, value, tolerance);

            value = (double)workbook.Evaluate("STDEV(Data!H:H)");
            Assert.AreEqual(47.34511769, value, tolerance);

            // Need at least two values, otherwise returns error
            Assert.AreEqual(XLError.DivisionByZero, workbook.Evaluate("STDEV(1)"));
            Assert.AreEqual(0, workbook.Evaluate("STDEV(0, 0)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(0.707106781, (double)workbook.Evaluate("STDEV({0, 1, \"Hello\", FALSE, TRUE})"), tolerance);

            // Reference argument only uses number, ignores blanks, logical and text
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = true;
            ws.Cell("Z3").Value = "100";
            ws.Cell("Z4").Value = "hello";
            ws.Cell("Z5").Value = 0;
            ws.Cell("Z6").Value = 1;
            Assert.AreEqual(0.707106781, (double)ws.Evaluate("STDEV(Z1:Z6)"), tolerance);

            AssertScalarToNumberConversion("STDEV", 0.707106781);
            AssertAnyErrorIsPropagated("STDEV");
        }

        [Test]
        [DefaultFloatingPointTolerance(tolerance)]
        public void StDevA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Example from specification
            Assert.AreEqual(23.72902583, (double)ws.Evaluate("STDEVA(123, 134, 143, 173, 112, 109)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(0.707106781, (double)ws.Evaluate("STDEVA({0, 1, \"9\", \"Hello\", FALSE, TRUE})"));

            // Reference argument ignores blanks, uses numbers, logical and text as zero
            ws.Cell("A1").Value = Blank.Value; // Ignore
            ws.Cell("A2").Value = true; // Include
            ws.Cell("A3").Value = ""; // Consider 0
            ws.Cell("A4").Value = "100"; // Consider 0
            ws.Cell("A5").Value = "hello"; // Consider 0
            ws.Cell("A6").Value = 5;
            ws.Cell("A7").Value = 7;
            Assert.AreEqual(3.060501048, (double)ws.Evaluate("STDEVA(A1:A7)"));

            // Need at least one sample, otherwise returns error (text in array is ignored)
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("STDEVA({\"hello\"})"));

            AssertScalarToNumberConversion("STDEVA", 0.707106781);
            AssertAnyErrorIsPropagated("STDEVA");
        }

        [Test]
        public void StDevP()
        {
            var ws = workbook.Worksheets.First();

            // Example from specification
            Assert.AreEqual(21.66153785, (double)ws.Evaluate("STDEVP(123, 134, 143, 173, 112, 109)"), tolerance);

            // Column D contains only region names (non-convertible text), thus reference contains less than 1 sample that is required
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("STDEVP(D3:D45)"));

            // Calculate StDevP from numeric values (reference contains only numbers)
            Assert.AreEqual(46.79135458, (double)ws.Evaluate("STDEVP(H3:H45)"), tolerance);

            // StDevP ignores text values/blanks in the H column and only uses numeric ones, the result is same as the reference above that contains only numbers
            Assert.AreEqual(46.79135458, (double)ws.Evaluate("STDEVP(H:H)"), tolerance);

            Assert.AreEqual(46.79135458, (double)workbook.Evaluate("STDEVP(Data!H:H)"), tolerance);

            // If sample size is 0, return error
            Assert.AreEqual(XLError.DivisionByZero, workbook.Evaluate("STDEVP({TRUE})"));
            Assert.AreEqual(0, workbook.Evaluate("STDEVP(100)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(0.5, workbook.Evaluate("STDEVP({0, 1, \"Hello\", FALSE, TRUE})"));

            // Reference argument only uses numbers, ignores blanks, logical and text
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = true;
            ws.Cell("Z3").Value = "100";
            ws.Cell("Z4").Value = "hello";
            ws.Cell("Z5").Value = 0;
            ws.Cell("Z6").Value = 1;
            Assert.AreEqual(0.5, ws.Evaluate("STDEVP(Z1:Z6)"));

            AssertScalarToNumberConversion("STDEVP", 0.5);
            AssertAnyErrorIsPropagated("STDEVP");
        }

        [Test]
        [DefaultFloatingPointTolerance(tolerance)]
        public void StDevPA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Example from specification
            Assert.AreEqual(21.66153785, (double)ws.Evaluate("STDEVPA(123, 134, 143, 173, 112, 109)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(0.5, (double)ws.Evaluate("STDEVPA({0, 1, \"9\", \"Hello\", FALSE, TRUE})"));

            // Reference argument ignores blanks, uses numbers, logical and text as zero
            ws.Cell("A1").Value = Blank.Value; // Ignore
            ws.Cell("A2").Value = true; // Include
            ws.Cell("A3").Value = ""; // Consider 0
            ws.Cell("A4").Value = "100"; // Consider 0
            ws.Cell("A5").Value = "hello"; // Consider 0
            ws.Cell("A6").Value = 5;
            ws.Cell("A7").Value = 7;
            Assert.AreEqual(2.793842436, (double)ws.Evaluate("STDEVPA(A1:A7)"));

            // Need at least one sample, otherwise returns error (text in array is ignored)
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("STDEVPA({\"hello\"})"));

            AssertScalarToNumberConversion("STDEVPA", 0.5);
            AssertAnyErrorIsPropagated("STDEVPA");
        }

        [TestCase(@"=SUMIF(A1:A10, 1, A1:A10)", 1)]
        [TestCase(@"=SUMIF(A1:A10, 2.0, A1:A10)", 2)]
        [TestCase(@"=SUMIF(A1:A10, 3, A1:A10)", 3)]
        [TestCase(@"=SUMIF(A1:A10, ""3"", A1:A10)", 3)]
        [TestCase(@"=SUMIF(A1:A10, 43831, A1:A10)", 43831)]
        [TestCase(@"=SUMIF(A1:A10, DATE(2020, 1, 1), A1:A10)", 43831)]
        [TestCase(@"=SUMIF(A1:A10, TRUE, A1:A10)", 0)]
        public void SumIf_MixedData(string formula, double expected)
        {
            // We follow to Excel's convention.
            // Excel treats 1 and TRUE as unequal, but 3 and "3" as equal
            // LibreOffice Calc handles some SUMIF and COUNTIF differently, e.g. it treats 1 and TRUE as equal, but 3 and "3" differently
            var ws = workbook.Worksheet("MixedData");
            Assert.AreEqual(expected, ws.Evaluate(formula));
        }

        [Test]
        public void SumIf_specification_examples()
        {
            // Test examples from specification.
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 3;
            ws.Cell("B1").Value = 10;
            ws.Cell("C1").Value = 7;
            ws.Cell("D1").Value = 10;

            Assert.AreEqual(20, ws.Evaluate("SUMIF(A1:D1,\"=10\")"));
            Assert.AreEqual(27, ws.Evaluate("SUMIF(A1:D1,\">5\")"));
            Assert.AreEqual(10, ws.Evaluate("SUMIF(A1:D1,\"<>10\")"));

            ws.Cell("A2").Value = "apples";
            ws.Cell("B2").Value = "melons";
            ws.Cell("C2").Value = 10;
            ws.Cell("D2").Value = 15;
            Assert.AreEqual(10, ws.Evaluate("SUMIF(A2:B2,\"*es\",C2:D2)"));
        }

        [Test]
        [TestCase("COUNT(G:I,G:G,H:I)", 258d, Description = "COUNT overlapping columns")]
        [TestCase("COUNT(6:8,6:6,7:8)", 30d, Description = "COUNT overlapping rows")]
        [TestCase("COUNTBLANK(H:J)", 3145640d, Description = "COUNTBLANK columns")]
        [TestCase("COUNTBLANK(7:9)", 49128d, Description = "COUNTBLANK rows")]
        [TestCase("COUNT(1:1048576)", 216d, Description = "COUNT worksheet")]
        [TestCase("COUNTBLANK(1:1048576)", 17179868831d, Description = "COUNTBLANK worksheet")]
        [TestCase("SUM(H:J)", 20501.15d, Description = "SUM columns")]
        [TestCase("SUM(4:5)", 85366.12d, Description = "SUM rows")]
        [TestCase("SUMIF(G:G,50,H:H)", 24.98d, Description = "SUMIF columns")]
        [TestCase("SUMIF(G23:G52,\"\",H3:H32)", 53.24d, Description = "SUMIF ranges")]
        [TestCase("SUMIFS(H:H,G:G,50,I:I,\">900\")", 19.99d, Description = "SUMIFS columns")]
        public void TallySkipsEmptyCells(string formulaA1, double expectedResult)
        {
            using (var wb = SetupWorkbook())
            {
                var ws = wb.Worksheets.First();
                //Let's pre-initialize cells we need so they didn't affect the result
                ws.Range("A1:J45").Style.Fill.BackgroundColor = XLColor.Amber;
                ws.Cell("ZZ1000").Value = 1;

                var actualResult = (double)ws.Evaluate(formulaA1);

                Assert.AreEqual(expectedResult, actualResult, tolerance);
            }
        }

        [Test]
        public void Var()
        {
            var ws = workbook.Worksheets.First();

            // Example from specification
            Assert.AreEqual(2683.2, ws.Evaluate("VAR(1202,1220,1323,1254,1302)"));

            // Only non-convertible text in D column, thus less than 2 samples.
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("VAR(D3:D45)"));

            // Calculate VAR from numeric values (reference contains only numbers)
            Assert.AreEqual(2241.560169, (double)ws.Evaluate("VAR(H3:H45)"), tolerance);

            // Ignores text values in the H column and only uses numeric ones, same as reference with only number
            Assert.AreEqual(2241.560169, (double)ws.Evaluate("VAR(H:H)"), tolerance);
            Assert.AreEqual(2241.560169, (double)workbook.Evaluate("VAR(Data!H:H)"), tolerance);

            // Need at least two samples, otherwise returns error
            Assert.AreEqual(XLError.DivisionByZero, workbook.Evaluate("VAR({\"hello\"})"));
            Assert.AreEqual(XLError.DivisionByZero, workbook.Evaluate("VAR(5)"));
            Assert.AreEqual(0.5, workbook.Evaluate("VAR(5, 6)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(0.5, workbook.Evaluate("VAR({0, 1, \"Hello\", FALSE, TRUE})"));

            // Reference argument only uses number, ignores blanks, logical and text
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = true;
            ws.Cell("Z3").Value = "100";
            ws.Cell("Z4").Value = "hello";
            ws.Cell("Z5").Value = 0;
            ws.Cell("Z6").Value = 1;
            Assert.AreEqual(0.5, ws.Evaluate("VAR(Z1:Z6)"));

            AssertScalarToNumberConversion("VAR", 0.5);
            AssertAnyErrorIsPropagated("VAR");
        }

        [Test]
        [DefaultFloatingPointTolerance(tolerance)]
        public void VarA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Example from specification
            Assert.AreEqual(2683.2, ws.Evaluate("VARA(1202, 1220, 1323, 1254, 1302)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(2, ws.Evaluate("VARA({5, 7, \"9\", \"Hello\", FALSE, TRUE})"));

            // Reference argument ignores blanks, uses numbers, logical and text as zero
            ws.Cell("A1").Value = Blank.Value; // Ignore
            ws.Cell("A2").Value = true; // Include
            ws.Cell("A3").Value = ""; // Consider 0
            ws.Cell("A4").Value = "100"; // Consider 0
            ws.Cell("A5").Value = "hello"; // Consider 0
            ws.Cell("A6").Value = 5;
            ws.Cell("A7").Value = 7;
            Assert.AreEqual(9.366666667, (double)ws.Evaluate("VARA(A1:A7)"));

            // Need at least one sample, otherwise returns error (text in array is ignored)
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("VARA({\"hello\"})"));

            AssertScalarToNumberConversion("VARA", 0.5);
            AssertAnyErrorIsPropagated("VARA");
        }

        [Test]
        public void VarP()
        {
            var ws = workbook.Worksheets.First();

            // Example from specification
            Assert.AreEqual(2146.56, (double)ws.Evaluate("VARP(1202,1220,1323,1254,1302)"), tolerance);

            // Only non-convertible text in D column, thus less than 1 sample.
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("VARP(D3:D45)"));

            // Calculate VARP from numeric values (reference contains only numbers)
            Assert.AreEqual(2189.430863, (double)ws.Evaluate("VARP(H3:H45)"), tolerance);

            // Ignores text values in the H column and only uses numeric ones, same as reference with only number
            Assert.AreEqual(2189.430863, (double)ws.Evaluate("VARP(H:H)"), tolerance);
            Assert.AreEqual(2189.430863, (double)workbook.Evaluate("VARP(Data!H:H)"), tolerance);

            // Need at least one sample, otherwise returns error
            Assert.AreEqual(XLError.DivisionByZero, workbook.Evaluate("VARP({\"hello\"})"));
            Assert.AreEqual(0, workbook.Evaluate("VARP(5)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(0.25, workbook.Evaluate("VARP({0, 1, \"Hello\", FALSE, TRUE})"));

            // Reference argument only uses number, ignores blanks, logical and text
            ws.Cell("Z1").Value = Blank.Value;
            ws.Cell("Z2").Value = true;
            ws.Cell("Z3").Value = "100";
            ws.Cell("Z4").Value = "hello";
            ws.Cell("Z5").Value = 0;
            ws.Cell("Z6").Value = 1;
            Assert.AreEqual(0.25, ws.Evaluate("VARP(Z1:Z6)"));

            AssertScalarToNumberConversion("VARP", 0.25);
            AssertAnyErrorIsPropagated("VARP");
        }

        [Test]
        [DefaultFloatingPointTolerance(tolerance)]
        public void VarPA()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();

            // Example from specification
            Assert.AreEqual(2146.56, ws.Evaluate("VARPA(1202, 1220, 1323, 1254, 1302)"));

            // Array non-number arguments are ignored
            Assert.AreEqual(1, ws.Evaluate("VARPA({5, 7, \"9\", \"Hello\", FALSE, TRUE})"));

            // Reference argument ignores blanks, uses numbers, logical and text as zero
            ws.Cell("A1").Value = Blank.Value; // Ignore
            ws.Cell("A2").Value = true; // Include
            ws.Cell("A3").Value = ""; // Consider 0
            ws.Cell("A4").Value = "100"; // Consider 0
            ws.Cell("A5").Value = "hello"; // Consider 0
            ws.Cell("A6").Value = 5;
            ws.Cell("A7").Value = 7;
            Assert.AreEqual(7.805555556, (double)ws.Evaluate("VARPA(A1:A7)"));

            // Need at least one sample, otherwise returns error (text in array is ignored)
            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("VARPA({\"hello\"})"));

            AssertScalarToNumberConversion("VARPA", 0.25);
            AssertAnyErrorIsPropagated("VARPA");
        }

        [Test]
        public void Large()
        {
            var ws = workbook.Worksheet("Data");
            var value = ws.Evaluate("LARGE(G1:G45, 1)");
            Assert.AreEqual(96, value);

            value = ws.Evaluate("LARGE(G1:G45, 7)");
            Assert.AreEqual(87, value);

            value = ws.Evaluate("LARGE(G1:G45, 0)");
            Assert.AreEqual(XLError.NumberInvalid, value);

            value = ws.Evaluate("LARGE(G1:G45, -1)");
            Assert.AreEqual(XLError.NumberInvalid, value);

            value = ws.Evaluate("LARGE(G1:G45,\"test\")");
            Assert.AreEqual(XLError.IncompatibleValue, value);

            value = ws.Evaluate("LARGE(C:C,7)");
            Assert.AreEqual(42623, value);

            value = ws.Evaluate("LARGE(D:D,7)");
            Assert.AreEqual(XLError.NumberInvalid, value);

            ws = workbook.Worksheet("MixedData");

            value = ws.Evaluate("LARGE(A1:A7,6)");
            Assert.AreEqual(XLError.NumberInvalid, value);

            // Ignores non-numbers.
            value = ws.Evaluate("LARGE(A1:A7,5)");
            Assert.AreEqual(1, value);

            // Accepts non-area references.
            value = ws.Evaluate("LARGE((A1:A2,A4:A6),2)");
            Assert.AreEqual(3, value);

            // Errors are returned.
            value = ws.Evaluate("LARGE({ 1, 2, #N/A }, 1)");
            Assert.AreEqual(XLError.NoValueAvailable, value);

            // Uses ceiling logic for number (1.1 -> 2) + can use arrays.
            value = ws.Evaluate("LARGE({ 1, 2 }, 1.1)");
            Assert.AreEqual(1, value);

            // If a scalar number-like value supplied, it is converted to number.
            value = ws.Evaluate("LARGE(\"1 1/2\", 1)");
            Assert.AreEqual(1.5, value);

            // When the scalar can't be converted, return conversion error.
            value = ws.Evaluate("LARGE(\"test\", 1)");
            Assert.AreEqual(XLError.IncompatibleValue, value);
        }

        [Test]
        public void Small()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { 3, 4, 5, 2, 3, 4, 6, 4, 7 });
            ws.Cell("B1").InsertData(new object[] { 1, 4, 8, 3, 7, 12, 54, 8, 23 });

            // Examples from specification
            Assert.AreEqual(4, ws.Evaluate("SMALL(A1:A9,4)"));
            Assert.AreEqual(3, ws.Evaluate("SMALL(B1:B9,2)"));

            // Non-numbers are skipped, k after the last number
            ws.Cell("C1").Value = 2;
            ws.Cell("C2").Value = "1";
            ws.Cell("C3").Value = true;
            Assert.AreEqual(2, ws.Evaluate("SMALL(C1:C4,1)"));
            Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("SMALL(C1:C4,2)"));

            // k is truncated, but it can't be more than the count
            Assert.AreEqual(1, ws.Evaluate("SMALL({ 1, 2 }, 1.1)"));
            Assert.AreEqual(1, ws.Evaluate("SMALL({ 1, 2, 3 }, 1.9999999)"));
            Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("SMALL({ 1, 2 }, 2.0001)"));
            Assert.AreEqual(XLError.NumberInvalid, ws.Evaluate("SMALL({ 1, 2 }, 0)"));

            // Errors are returned
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate("SMALL({ 1, 2, #N/A }, 1)"));
        }

        private XLWorkbook SetupWorkbook()
        {
            var wb = new XLWorkbook();
            var ws1 = wb.AddWorksheet("Data");
            var data = new object[]
            {
                new {Id=1, OrderDate = DateTime.Parse("2015-01-06"), Region = "East", Rep = "Jones", Item = "Pencil", Units = 95, UnitCost = 1.99, Total = 189.05 },
                new {Id=2, OrderDate = DateTime.Parse("2015-01-23"), Region = "Central", Rep = "Kivell", Item = "Binder", Units = 50, UnitCost = 19.99, Total = 999.5},
                new {Id=3, OrderDate = DateTime.Parse("2015-02-09"), Region = "Central", Rep = "Jardine", Item = "Pencil", Units = 36, UnitCost = 4.99, Total = 179.64},
                new {Id=4, OrderDate = DateTime.Parse("2015-02-26"), Region = "Central", Rep = "Gill", Item = "Pen", Units = 27, UnitCost = 19.99, Total = 539.73},
                new {Id=5, OrderDate = DateTime.Parse("2015-03-15"), Region = "West", Rep = "Sorvino", Item = "Pencil", Units = 56, UnitCost = 2.99, Total = 167.44},
                new {Id=6, OrderDate = DateTime.Parse("2015-04-01"), Region = "East", Rep = "Jones", Item = "Binder", Units = 60, UnitCost = 4.99, Total = 299.4},
                new {Id=7, OrderDate = DateTime.Parse("2015-04-18"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 75, UnitCost = 1.99, Total = 149.25},
                new {Id=8, OrderDate = DateTime.Parse("2015-05-05"), Region = "Central", Rep = "Jardine", Item = "Pencil", Units = 90, UnitCost = 4.99, Total = 449.1},
                new {Id=9, OrderDate = DateTime.Parse("2015-05-22"), Region = "West", Rep = "Thompson", Item = "Pencil", Units = 32, UnitCost = 1.99, Total = 63.68},
                new {Id=10, OrderDate = DateTime.Parse("2015-06-08"), Region = "East", Rep = "Jones", Item = "Binder", Units = 60, UnitCost = 8.99, Total = 539.4},
                new {Id=11, OrderDate = DateTime.Parse("2015-06-25"), Region = "Central", Rep = "Morgan", Item = "Pencil", Units = 90, UnitCost = 4.99, Total = 449.1},
                new {Id=12, OrderDate = DateTime.Parse("2015-07-12"), Region = "East", Rep = "Howard", Item = "Binder", Units = 29, UnitCost = 1.99, Total = 57.71},
                new {Id=13, OrderDate = DateTime.Parse("2015-07-29"), Region = "East", Rep = "Parent", Item = "Binder", Units = 81, UnitCost = 19.99, Total = 1619.19},
                new {Id=14, OrderDate = DateTime.Parse("2015-08-15"), Region = "East", Rep = "Jones", Item = "Pencil", Units = 35, UnitCost = 4.99, Total = 174.65},
                new {Id=15, OrderDate = DateTime.Parse("2015-09-01"), Region = "Central", Rep = "Smith", Item = "Desk", Units = 2, UnitCost = 125, Total = 250},
                new {Id=16, OrderDate = DateTime.Parse("2015-09-18"), Region = "East", Rep = "Jones", Item = "Pen Set", Units = 16, UnitCost = 15.99, Total = 255.84},
                new {Id=17, OrderDate = DateTime.Parse("2015-10-05"), Region = "Central", Rep = "Morgan", Item = "Binder", Units = 28, UnitCost = 8.99, Total = 251.72},
                new {Id=18, OrderDate = DateTime.Parse("2015-10-22"), Region = "East", Rep = "Jones", Item = "Pen", Units = 64, UnitCost = 8.99, Total = 575.36},
                new {Id=19, OrderDate = DateTime.Parse("2015-11-08"), Region = "East", Rep = "Parent", Item = "Pen", Units = 15, UnitCost = 19.99, Total = 299.85},
                new {Id=20, OrderDate = DateTime.Parse("2015-11-25"), Region = "Central", Rep = "Kivell", Item = "Pen Set", Units = 96, UnitCost = 4.99, Total = 479.04},
                new {Id=21, OrderDate = DateTime.Parse("2015-12-12"), Region = "Central", Rep = "Smith", Item = "Pencil", Units = 67, UnitCost = 1.29, Total = 86.43},
                new {Id=22, OrderDate = DateTime.Parse("2015-12-29"), Region = "East", Rep = "Parent", Item = "Pen Set", Units = 74, UnitCost = 15.99, Total = 1183.26},
                new {Id=23, OrderDate = DateTime.Parse("2016-01-15"), Region = "Central", Rep = "Gill", Item = "Binder", Units = 46, UnitCost = 8.99, Total = 413.54},
                new {Id=24, OrderDate = DateTime.Parse("2016-02-01"), Region = "Central", Rep = "Smith", Item = "Binder", Units = 87, UnitCost = 15, Total = 1305},
                new {Id=25, OrderDate = DateTime.Parse("2016-02-18"), Region = "East", Rep = "Jones", Item = "Binder", Units = 4, UnitCost = 4.99, Total = 19.96},
                new {Id=26, OrderDate = DateTime.Parse("2016-03-07"), Region = "West", Rep = "Sorvino", Item = "Binder", Units = 7, UnitCost = 19.99, Total = 139.93},
                new {Id=27, OrderDate = DateTime.Parse("2016-03-24"), Region = "Central", Rep = "Jardine", Item = "Pen Set", Units = 50, UnitCost = 4.99, Total = 249.5},
                new {Id=28, OrderDate = DateTime.Parse("2016-04-10"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 66, UnitCost = 1.99, Total = 131.34},
                new {Id=29, OrderDate = DateTime.Parse("2016-04-27"), Region = "East", Rep = "Howard", Item = "Pen", Units = 96, UnitCost = 4.99, Total = 479.04},
                new {Id=30, OrderDate = DateTime.Parse("2016-05-14"), Region = "Central", Rep = "Gill", Item = "Pencil", Units = 53, UnitCost = 1.29, Total = 68.37},
                new {Id=31, OrderDate = DateTime.Parse("2016-05-31"), Region = "Central", Rep = "Gill", Item = "Binder", Units = 80, UnitCost = 8.99, Total = 719.2},
                new {Id=32, OrderDate = DateTime.Parse("2016-06-17"), Region = "Central", Rep = "Kivell", Item = "Desk", Units = 5, UnitCost = 125, Total = 625},
                new {Id=33, OrderDate = DateTime.Parse("2016-07-04"), Region = "East", Rep = "Jones", Item = "Pen Set", Units = 62, UnitCost = 4.99, Total = 309.38},
                new {Id=34, OrderDate = DateTime.Parse("2016-07-21"), Region = "Central", Rep = "Morgan", Item = "Pen Set", Units = 55, UnitCost = 12.49, Total = 686.95},
                new {Id=35, OrderDate = DateTime.Parse("2016-08-07"), Region = "Central", Rep = "Kivell", Item = "Pen Set", Units = 42, UnitCost = 23.95, Total = 1005.9},
                new {Id=36, OrderDate = DateTime.Parse("2016-08-24"), Region = "West", Rep = "Sorvino", Item = "Desk", Units = 3, UnitCost = 275, Total = 825},
                new {Id=37, OrderDate = DateTime.Parse("2016-09-10"), Region = "Central", Rep = "Gill", Item = "Pencil", Units = 7, UnitCost = 1.29, Total = 9.03},
                new {Id=38, OrderDate = DateTime.Parse("2016-09-27"), Region = "West", Rep = "Sorvino", Item = "Pen", Units = 76, UnitCost = 1.99, Total = 151.24},
                new {Id=39, OrderDate = DateTime.Parse("2016-10-14"), Region = "West", Rep = "Thompson", Item = "Binder", Units = 57, UnitCost = 19.99, Total = 1139.43},
                new {Id=40, OrderDate = DateTime.Parse("2016-10-31"), Region = "Central", Rep = "Andrews", Item = "Pencil", Units = 14, UnitCost = 1.29, Total = 18.06},
                new {Id=41, OrderDate = DateTime.Parse("2016-11-17"), Region = "Central", Rep = "Jardine", Item = "Binder", Units = 11, UnitCost = 4.99, Total = 54.89},
                new {Id=42, OrderDate = DateTime.Parse("2016-12-04"), Region = "Central", Rep = "Jardine", Item = "Binder", Units = 94, UnitCost = 19.99, Total = 1879.06},
                new {Id=43, OrderDate = DateTime.Parse("2016-12-21"), Region = "Central", Rep = "Andrews", Item = "Binder", Units = 28, UnitCost = 4.99, Total = 139.72}
            };

            ws1.FirstCell()
                .CellBelow()
                .CellRight()
                .InsertTable(data, "Table1");

            var ws2 = wb.AddWorksheet("MixedData");
            ws2.FirstCell().InsertData(new object[] { 1, 2.0, "3", 3, new DateTime(2020, 1, 1), true, new TimeSpan(10, 5, 30, 10) });

            return wb;
        }

        private static void AssertScalarToNumberConversion(string functionName, double result)
        {
            // Scalar blank is converted to 0
            Assert.AreEqual(result, (double)XLWorkbook.EvaluateExpr($"{functionName}(IF(TRUE,), 1)"));

            // Scalar logical is converted to a number
            Assert.AreEqual(result, (double)XLWorkbook.EvaluateExpr($"{functionName}(FALSE, TRUE)"));
            Assert.AreEqual(result, (double)XLWorkbook.EvaluateExpr($"{functionName}(0, TRUE)"));
            Assert.AreEqual(result, (double)XLWorkbook.EvaluateExpr($"{functionName}(FALSE, 1)"));

            // Scalar text is converted to a number
            Assert.AreEqual(result, (double)XLWorkbook.EvaluateExpr($"{functionName}(\"0\", \"1\")"));
            Assert.AreEqual(result, (double)XLWorkbook.EvaluateExpr($"{functionName}(\"1\", \"0 0/2\")"));

            // Scalar text that is not convertible returns error
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr($"{functionName}(5, \"Hello\")"));
        }

        /// <summary>
        /// Assert that a function propagates any error, whether from scalar, array or reference argument.
        /// </summary>
        /// <param name="functionName">Name of a function that accepts any value as argument.</param>
        private static void AssertAnyErrorIsPropagated(string functionName)
        {
            // Scalar error is propagated
            Assert.AreEqual(XLError.NullValue, XLWorkbook.EvaluateExpr($"{functionName}(1, #NULL!)"));

            // Array error is propagated
            Assert.AreEqual(XLError.NullValue, XLWorkbook.EvaluateExpr($"{functionName}({{1, #NULL!}})"));

            // Reference error is propagated
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B1").Value = XLError.NoValueAvailable;
            ws.Cell("B2").Value = 1;
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate($"{functionName}(B1)"));
            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate($"{functionName}(B1:B2)"));
        }

        [TestCase("AVERAGEIF(B2:B5,\"<23000\")", 14000)]
        [TestCase("AVERAGEIF(A2:A5,\"<250000\")", 150000)]
        [TestCase("AVERAGEIF(A2:A5,\">250000\",B2:B5)", 24500)]
        [TestCase("AVERAGEIF(A2:A5,\">250000\",B2)", 24500)] // The average range gets the shape of the range
        [TestCase("AVERAGEIF(C2:C6,\"=*West\",D2:D6)", 16733.5)]
        [TestCase("AVERAGEIF(C2:C6,\"<>*(New Office)\",D2:D6)", 18589)]
        [TestCase("AVERAGEIFS(B2:B5,A2:A5,\">100000\",A2:A5,\"<400000\")", 17500)]
        [TestCase("AVERAGEIFS(D2:D6,C2:C6,\"*e*\",D2:D6,\">10000\")", 34733.5)]
        public void AverageIf_averages_cells_that_match_criteria(string formula, double expected)
        {
            using var wb = CreateAverageIfWorkbook();
            Assert.AreEqual(expected, (double)wb.Worksheet(1).Evaluate(formula), XLHelper.Epsilon);
        }

        [TestCase("AVERAGEIF(A2:A5,\"<95000\")", XLError.DivisionByZero)]
        [TestCase("AVERAGEIF(C2:C5,\"East\")", XLError.DivisionByZero)] // A text is not averaged
        [TestCase("AVERAGEIF({1,2},1)", XLError.IncompatibleValue)]
        [TestCase("AVERAGEIF(A2:A5,1,{1,2})", XLError.IncompatibleValue)]
        [TestCase("AVERAGEIFS(A2:A5,B2:B5,0)", XLError.DivisionByZero)]
        [TestCase("AVERAGEIFS(A2:A5,B2:B4,7000)", XLError.IncompatibleValue)] // Different size
        [TestCase("AVERAGEIFS({1,2},B2:B4,7000)", XLError.IncompatibleValue)]
        [TestCase("AVERAGEIFS(A2:A5,{1,2},7000)", XLError.IncompatibleValue)]
        public void AverageIf_error(string formula, XLError expected)
        {
            using var wb = CreateAverageIfWorkbook();
            Assert.AreEqual(expected, wb.Worksheet(1).Evaluate(formula));
        }

        [TestCase("SUMIF(A1:A3,\">1\",B1:B3)")]
        [TestCase("SUMIFS(B1:B3,A1:A3,\">1\")")]
        [TestCase("AVERAGEIF(A1:A3,\">1\",B1:B3)")]
        [TestCase("AVERAGEIFS(B1:B3,A1:A3,\">1\")")]
        public void Error_in_matched_cell_is_result(string formula)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { 1, 2, 3 });
            ws.Cell("B1").InsertData(new object[] { 1, 2, 3 });
            ws.Cell("B2").Value = XLError.NoValueAvailable;

            Assert.AreEqual(XLError.NoValueAvailable, ws.Evaluate(formula));
            Assert.AreNotEqual(XLError.NoValueAvailable, ws.Evaluate(formula.Replace(">1", "<>2")));
        }

        private static XLWorkbook CreateAverageIfWorkbook()
        {
            var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[][]
            {
                new object[] { "Property Value", "Commission", "Region", "Profits" },
                new object[] { 100000, 7000, "East", 45678 },
                new object[] { 200000, 14000, "West", 23789 },
                new object[] { 300000, 21000, "North", -4789 },
                new object[] { 400000, 28000, "South (New Office)", 0 },
                new object[] { null, null, "MidWest", 9678 },
            });
            return wb;
        }

        [TestCase("CORREL({3,2,4,5,6},{9,7,12,15,17})", 0.997054485501581)]
        [TestCase("PEARSON({9,7,5,3,1},{10,6,1,5,3})", 0.6993786061802354)]
        [TestCase("RSQ({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})", 0.057950191570881)]
        [TestCase("COVAR({3,2,4,5,6},{9,7,12,15,17})", 5.2)]
        [TestCase("SLOPE({2,3,9,1,8,7,5},{6,5,11,7,5,4,4})", 0.305555555555556)]
        [TestCase("INTERCEPT({2,3,9,1,8},{6,5,11,7,5})", 0.048387096774194)]
        [TestCase("FORECAST(30,{6,7,9,15,21},{20,28,31,38,40})", 10.607253086419753)]
        [TestCase("SLOPE({1;2;3},{1,2,3})", 1)] // The shape can be different
        [TestCase("SLOPE({1,\"text\",3,4},{1,2,TRUE,4})", 1)] // A pair with another type is ignored
        [TestCase("SLOPE({1,2,3}*2,{1,2,3})", 2)]
        [TestCase("COVAR(2,3)", 0)]
        public void Function_of_paired_numbers(string formula, double expected)
        {
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1e-12);
        }

        [TestCase("CORREL({1,2},{1,2,3})", XLError.NoValueAvailable)]
        [TestCase("CORREL({1,2},{3,3})", XLError.DivisionByZero)]
        [TestCase("CORREL({3,3},{1,2})", XLError.DivisionByZero)]
        [TestCase("CORREL({\"a\",\"b\"},{1,2})", XLError.DivisionByZero)]
        [TestCase("RSQ({1,2},{3,3})", XLError.DivisionByZero)]
        [TestCase("RSQ({1,2},{1,2,3})", XLError.NoValueAvailable)]
        [TestCase("RSQ({\"a\",\"b\"},{1,2})", XLError.NoValueAvailable)]
        [TestCase("PEARSON({\"a\",\"b\"},{1,2})", XLError.NoValueAvailable)]
        [TestCase("PEARSON({1,2},{3,3})", XLError.DivisionByZero)]
        [TestCase("COVAR({1,2},{1,2,3})", XLError.NoValueAvailable)]
        [TestCase("COVAR({\"a\",\"b\"},{1,2})", XLError.DivisionByZero)]
        [TestCase("SLOPE({1,2,3},{0.1,0.1,0.1})", XLError.DivisionByZero)] // The mean differs from 0.1 in the last digit
        [TestCase("SLOPE({\"a\",\"b\"},{1,2})", XLError.NoValueAvailable)]
        [TestCase("INTERCEPT({1,2,3},{1,1,1})", XLError.DivisionByZero)]
        [TestCase("FORECAST(1,{1,2,3},{1,1,1})", XLError.DivisionByZero)]
        [TestCase("FORECAST(\"text\",{1,2,3},{1,2,3})", XLError.IncompatibleValue)]
        [TestCase("SLOPE({1,#NUM!},{#REF!,2})", XLError.NumberInvalid)] // An error of the first array has a priority
        [TestCase("SLOPE({1,2},{#REF!,#NUM!})", XLError.CellReference)]
        [TestCase("SLOPE(#DIV/0!,{1,2,3})", XLError.DivisionByZero)] // An error has a priority over a different size
        [TestCase("FORECAST(1,{1,2,3},#DIV/0!)", XLError.DivisionByZero)]
        [TestCase("SLOPE(1,{1,2,3})", XLError.NoValueAvailable)]
        public void Function_of_paired_numbers_error(string formula, XLError expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Function_of_paired_numbers_reads_cells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { "y", 1, 2, 3 });
            ws.Cell("B1").InsertData(new object[] { "x", 10, 20, 30 });

            Assert.AreEqual(0.1, (double)ws.Evaluate("SLOPE(A1:A10,B1:B10)"), 1e-12);
            Assert.AreEqual(4, (double)ws.Evaluate("FORECAST(40,A1:A10,B1:B10)"), 1e-12);
        }

        // The expected values are from the error function of the Python math module.
        [TestCase(-10, 7.619853024160593e-24)]
        [TestCase(-5, 2.866515718791946e-07)]
        [TestCase(-3, 0.0013498980316300957)]
        [TestCase(-2.99, 0.0013948872354922503)]
        [TestCase(0, 0.5)]
        [TestCase(0.5, 0.6914624612740131)]
        [TestCase(3.5, 0.9997673709209645)]
        public void NormSDist_is_accurate(double z, double expected)
        {
            Assert.That((double)XLWorkbook.EvaluateExpr(FormattableString.Invariant($"NORMSDIST({z})")), Is.EqualTo(expected).Within(1e-11).Percent);
        }

        // The expected values are from the statistics module of Python.
        [TestCase(1e-300, -37.0470962993612)]
        [TestCase(1e-20, -9.262340089798405)]
        [TestCase(1e-05, -4.2648907939228256)]
        [TestCase(0.01, -2.3263478740408408)]
        [TestCase(0.3, -0.5244005127080407)]
        [TestCase(0.975, 1.9599639845400536)]
        [TestCase(0.9999999, 5.199337582290662)]
        public void NormSInv_is_accurate(double probability, double expected)
        {
            Assert.That((double)XLWorkbook.EvaluateExpr(FormattableString.Invariant($"NORMSINV({probability:R})")), Is.EqualTo(expected).Within(1e-11).Percent);
        }

        [TestCase("NORMSDIST(1.333333)", 0.908788726)]
        [TestCase("NORMDIST(42,40,1.5,TRUE)", 0.90878878)]
        [TestCase("NORMDIST(42,40,1.5,FALSE)", 0.109340049)]
        [TestCase("NORMINV(0.908789,40,1.5)", 42.00000200)]
        public void Normal_distribution_reference_examples_from_excel_documentation(string formula, double expected)
        {
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1e-8);
        }

        [TestCase("NORMDIST(1,1,0,TRUE)", XLError.NumberInvalid)]
        [TestCase("NORMDIST(1,\"text\",1,TRUE)", XLError.IncompatibleValue)]
        [TestCase("NORMINV(0,0,1)", XLError.NumberInvalid)]
        [TestCase("NORMINV(1,0,1)", XLError.NumberInvalid)]
        [TestCase("NORMINV(0.5,0,0)", XLError.NumberInvalid)]
        [TestCase("NORMSINV(1)", XLError.NumberInvalid)]
        [TestCase("NORMSDIST(\"text\")", XLError.IncompatibleValue)]
        public void Normal_distribution_error(string formula, XLError expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [TestCase("PERCENTILE({1,2,3,4},0.3)", 1.9)]
        [TestCase("PERCENTILE({4,1,3,2},0)", 1)]
        [TestCase("PERCENTILE({4,1,3,2},1)", 4)]
        [TestCase("PERCENTILE({4,1,\"text\",TRUE,3,2},1)", 4)]
        [TestCase("PERCENTILE(5,0.5)", 5)]
        [TestCase("QUARTILE({1,2,4,7,8,9,10,12},1)", 3.5)]
        [TestCase("QUARTILE({1,2,4,7,8,9,10,12},2.9)", 7.5)] // The quart is truncated
        [TestCase("QUARTILE({1,2,4,7,8,9,10,12},4)", 12)]
        public void Percentile_interpolates(string formula, double expected)
        {
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), XLHelper.Epsilon);
        }

        [TestCase("PERCENTILE({1,2},-0.1)", XLError.NumberInvalid)]
        [TestCase("PERCENTILE({1,2},1.1)", XLError.NumberInvalid)]
        [TestCase("PERCENTILE({1,2},\"text\")", XLError.IncompatibleValue)]
        [TestCase("PERCENTILE({\"a\",\"b\"},0.5)", XLError.NumberInvalid)]
        [TestCase("PERCENTILE({1,#N/A},0.5)", XLError.NoValueAvailable)]
        [TestCase("QUARTILE({1,2},5)", XLError.NumberInvalid)]
        [TestCase("QUARTILE({1,2},-1)", XLError.NumberInvalid)]
        public void Percentile_error(string formula, XLError expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [TestCase("RANK(A3,A1:A7,1)", 3)]
        [TestCase("RANK(A2,A1:A7,1)", 5)]
        [TestCase("RANK(7,A1:A7)", 1)]
        [TestCase("RANK(3.5,A1:A7,0)", 2)]
        [TestCase("RANK(2,A1:A7)", 4)] // Two equal numbers take two ranks
        public void Rank_is_position_in_sorted_numbers(string formula, double expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { "Data", 7, 3.5, 3.5, 1, 2 });
            Assert.AreEqual(expected, (double)ws.Evaluate(formula));
        }

        [TestCase("RANK(5,A1:A2)", XLError.NoValueAvailable)] // The number is not in the list
        [TestCase("RANK(1,A1:A3)", XLError.DivisionByZero)]
        [TestCase("RANK(\"text\",A1:A2)", XLError.IncompatibleValue)]
        [TestCase("RANK(1,A1:A2,\"text\")", XLError.IncompatibleValue)]
        [TestCase("RANK(1,{1,2})", XLError.IncompatibleValue)]
        public void Rank_error(string formula, XLError expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { 1, 2 });
            ws.Cell("A3").Value = XLError.DivisionByZero;
            Assert.AreEqual(expected, ws.Evaluate(formula));
        }

        // The expected values are exact sums of fractions, rounded to 15 digits.
        [TestCase("BINOMDIST(600,1200,0.5,FALSE)", 0.0230281452686027)]
        [TestCase("BINOMDIST(600,1200,0.5,TRUE)", 0.511514072634301)]
        [TestCase("BINOMDIST(900,2000,0.5,TRUE)", 4.22854476775196E-06)]
        [TestCase("BINOMDIST(5,2000,0.001,TRUE)", 0.983490519580138)]
        [TestCase("BINOMDIST(650,1000,0.3,FALSE)", 3.2955560821801E-115)]
        [TestCase("BINOMDIST(510,1021,0.5,TRUE)", 0.5)]
        [TestCase("BINOMDIST(510,1021,0.5,FALSE)", 0.0249521732496687)]
        [TestCase("BINOMDIST(600,1025,0.6,TRUE)", 0.177537726159874)]
        [TestCase("BINOMDIST(600,1025,0.6,FALSE)", 0.0160344774765062)]
        [TestCase("BINOMDIST(514,1029,0.5,TRUE)", 0.5)]
        [TestCase("BINOMDIST(515,1029,0.5,TRUE)", 0.524855129936574)]
        [TestCase("BINOMDIST(514,1029,0.5,FALSE)", 0.0248551299365745)]
        [TestCase("BINOMDIST(310,900,0.1,FALSE)", 1.39095698754981E-87)] // A power is a denormal number
        [TestCase("BINOMDIST(315,800,0.1,FALSE)", 1.53930132857763E-106)]
        [TestCase("BINOMDIST(1200,1200,0.5,TRUE)", 1)]
        [TestCase("BINOMDIST(0,1200,0.001,FALSE)", 0.301013429093399)]
        [TestCase("BINOMDIST(1200,1200,0.999,FALSE)", 0.301013429093399)]
        [TestCase("BINOMDIST(0,2E9,1E-17,FALSE)", 0.9999999800000002)] // 1-1E-17 is 1 in a double
        [TestCase("BINOMDIST(0,2E9,1E-10,FALSE)", 0.818730753069795)]
        [TestCase("BINOMDIST(1,2E9,1E-10,TRUE)", 0.982476903700128)]
        [TestCase("BINOMDIST(3,1200,0,TRUE)", 1)]
        [TestCase("BINOMDIST(1200,1200,1,TRUE)", 1)]
        [TestCase("BINOMDIST(1199,1200,1,TRUE)", 0)]
        [Issue("189")]
        public void BinomDist_accepts_a_large_number_of_trials(string formula, double expected)
        {
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), expected * 2e-13);
        }

        [Test]
        [Issue("189")]
        public void BinomDist_does_not_read_each_term_for_a_large_number_of_trials()
        {
            // The sum of the terms before the mean and half of the term of the mean is 0.5.
            Assert.AreEqual(0.5, (double)XLWorkbook.EvaluateExpr("BINOMDIST(1E9,2E9,0.5,TRUE)-BINOMDIST(1E9,2E9,0.5,FALSE)/2"), 1e-10);
        }

        [TestCase("BINOMDIST(-1,10,0.5,TRUE)")]
        [TestCase("BINOMDIST(11,10,0.5,TRUE)")]
        [TestCase("BINOMDIST(1,2147483647,0.5,TRUE)")]
        [Issue("189")]
        public void BinomDist_returns_num_error_on_invalid_cumulative_calculations(string formula)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        [Issue("189")]
        public void Large_and_small_accept_a_full_sheet()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("S");
            var data = wb.AddWorksheet("Data");
            data.Cell("A1").Value = 4;
            data.Cell("XFD1048576").Value = -1;
            data.Cell("B2").Value = "text";
            ws.Cell("A1").FormulaA1 = "LARGE(Data!A:XFD,1)";
            ws.Cell("A2").FormulaA1 = "SMALL(Data!A:XFD,1)";
            ws.Cell("A3").FormulaA1 = "SMALL(Data!A:XFD,3)";

            Assert.AreEqual(4, ws.Cell("A1").Value);
            Assert.AreEqual(-1, ws.Cell("A2").Value);
            Assert.AreEqual(XLError.NumberInvalid, ws.Cell("A3").Value);
        }

        [Test]
        [Issue("189")]
        public void Large_reads_all_numbers_of_a_large_range()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(Enumerable.Range(1, 5000));

            Assert.AreEqual(1, ws.Evaluate("LARGE(A1:A5000,5000)"));
            Assert.AreEqual(5000, ws.Evaluate("LARGE(A:A,1)"));
        }
    }
}
