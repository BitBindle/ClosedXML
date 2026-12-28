using System;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    public class ReferenceOperatorsTests
    {
        #region Implicit intersection

        [Test]
        public void ImplicitIntersection_DoesNotAffectSingleCellReference()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").Value = -1;
            ws.Cell("D5").FormulaA1 = "ABS(B3:B3)";

            Assert.AreEqual(1, ws.Cell("D5").Value);
        }

        [Test]
        public void ImplicitIntersection_TakesReferenceFromHorizontalLine()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").Value = -1;
            ws.Cell("D3").FormulaA1 = "ABS(B1:B10)";

            Assert.AreEqual(1, ws.Cell("D3").Value);
        }

        [Test]
        public void ImplicitIntersection_TakesReferenceFromVerticalLine()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").Value = -1;
            ws.Cell("B5").FormulaA1 = "ABS(A3:Z3)";

            Assert.AreEqual(1, ws.Cell("B5").Value);
        }

        [Test]
        public void ImplicitIntersection_TakesReferenceEvenFromIntersectionEvenFromDifferentSheet()
        {
            using var wb = new XLWorkbook();
            var sheet1 = wb.AddWorksheet("Sheet1");
            sheet1.Cell("B3").Value = -1;

            var sheet2 = wb.AddWorksheet("Sheet2");
            sheet2.Cell("D3").FormulaA1 = "ABS(Sheet1!B1:B10)";

            Assert.AreEqual(1, sheet2.Cell("D3").Value);
        }

        [Test]
        public void ImplicitIntersection_WithoutIntersectionResultsInValueError()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").Value = -1;
            ws.Cell("D5").FormulaA1 = "ABS(B1:B4)";

            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("D5").Value);
        }

        [Test]
        public void ImplicitIntersection_CanWorkOnlyWithOneArea()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").Value = -1;
            ws.Cell("D3").FormulaA1 = "ABS((B1:B2,B3:B5))"; // A continous range made of two areas

            Assert.AreEqual(XLError.IncompatibleValue, ws.Cell("D3").Value);
        }

        [Test]
        public void ImplicitIntersection_IntersectionMustHaveSpanOfOneCell()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("B3").Value = -1;
            var horizontalIntersectionCell = ws.Cell("D3");
            horizontalIntersectionCell.FormulaA1 = "ABS(A1:B5)";
            Assert.AreEqual(XLError.IncompatibleValue, horizontalIntersectionCell.Value);

            var verticalIntersectionCell = ws.Cell("B5");
            verticalIntersectionCell.FormulaA1 = "ABS(A3:C4)";
            Assert.AreEqual(XLError.IncompatibleValue, verticalIntersectionCell.Value);
        }

        [TestCase("B2", "A1:A3*10", 20)]
        [TestCase("B5", "A1:A3*10", XLError.IncompatibleValue)]
        [TestCase("B5", "A1:B3*10", XLError.IncompatibleValue)]
        [TestCase("A5", "-A1:C1", -1)]
        [TestCase("D5", "-A1:C1", XLError.IncompatibleValue)]
        [TestCase("D2", "A1:A3&\"x\"", "2x")]
        [TestCase("D3", "A1:A3=3", true)]
        [TestCase("D2", "SUM(A1:A3*10)", 20)]
        [TestCase("D5", "SUM(A1:A3*10)", XLError.IncompatibleValue)]
        [TestCase("D2", "{1,2,3}*10", 10)]
        public void ImplicitIntersection_OperatorTakesOneCellOfRangeOperand(string address, string formula, object expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
            ws.Cell(address).FormulaA1 = formula;

            Assert.AreEqual(expected, ws.Cell(address).Value);
        }

        [TestCase("SUMPRODUCT(A1:A3*B1:B3)", 32)]
        [TestCase("SUMPRODUCT((A1:A3>1)*B1:B3)", 11)]
        [TestCase("MMULT({1,2,3}*1,B1:B3)", 32)]
        [TestCase("ROWS(A1:A3*1)", 3)]
        [TestCase("SUMPRODUCT(ABS(-A1:A3))", 6)]
        [TestCase("SUMPRODUCT(INDEX(A1:B3,0,2))", 15)]
        [TestCase("SUMPRODUCT(COUNTIF(A1:A3,A1:A3))", 3)]
        [TestCase("SUMPRODUCT(SUMIF(A1:A3,A1:A3,B1:B3))", 15)]
        [TestCase("INDEX(A1:A3*10,2)", 20)]
        [TestCase("MATCH(1,INDEX((A1:A3=2)*(B1:B3=5),0,1),0)", 2)]
        [TestCase("SUMX2MY2(A1:A3*2,B1:B3)", -21)]
        [TestCase("SUMX2PY2(A1:A3,B1:B3*2)", 322)]
        [TestCase("SUMXMY2(A1:A3*2,B1:B3+0)", 5)]
        [TestCase("MODE((A1:B3>2)*1)", 1)]
        [TestCase("MODE(5,A1:A3*0+5)", 5)]
        public void ImplicitIntersection_ArgumentOfArrayParameterIsEvaluatedAsArray(string formula, double expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 4 }, new[] { 2, 5 }, new[] { 3, 6 } });
            ws.Cell("D5").FormulaA1 = formula;

            Assert.AreEqual(expected, ws.Cell("D5").Value);
        }

        [Test]
        public void ImplicitIntersection_ValuesArgumentOfIrrIsEvaluatedAsArray()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { new[] { 1, 4 }, new[] { 2, 5 }, new[] { 3, 6 } });

            ws.Cell("E5").Value = 0.2;

            // The cash flows are 1, -1 and -3. The guess is not an array parameter, so E1:E9 gives the value of E5.
            ws.Cell("D5").FormulaA1 = "IRR(B1:B3-A1:A3*3,E1:E9)";

            var expected = 6 / (Math.Sqrt(13) - 1) - 1;
            var actual = ws.Cell("D5").Value;
            Assert.IsTrue(actual.IsNumber, $"The result is {actual}.");
            Assert.AreEqual(expected, actual.GetNumber(), 1e-7);
        }

        [Test]
        public void ImplicitIntersection_ArrayFormulaDoesNotIntersectOperands()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
            ws.Range("B5:B7").FormulaArrayA1 = "A1:A3*10";

            Assert.AreEqual(10, ws.Cell("B5").Value);
            Assert.AreEqual(20, ws.Cell("B6").Value);
            Assert.AreEqual(30, ws.Cell("B7").Value);
        }

        [TestCase("B2", "@A1:A3", 2)]
        [TestCase("B5", "@A1:A3", XLError.IncompatibleValue)]
        [TestCase("B2", "@A1:B3", XLError.IncompatibleValue)]
        [TestCase("B2", "@(A1,A2)", XLError.IncompatibleValue)]
        [TestCase("B5", "@A3", 3)]
        [TestCase("B2", "10*@A1:A3", 20)]
        [TestCase("B2", "@INDEX({4,5,6},0)", 4)]
        [TestCase("B3", "_xlfn.SINGLE(A1:A3)", 3)]
        [TestCase("B3", "SINGLE({7,8})", 7)]
        public void ImplicitIntersectionOperator_TakesOneValue(string address, string formula, object expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new[] { 1, 2, 3 });
            ws.Cell(address).FormulaA1 = formula;

            Assert.AreEqual(expected, ws.Cell(address).Value);
        }

        #endregion

        #region Reference range operator

        [TestCase("A1:B2", 4)]
        [TestCase("A1:B5:C3", 3 * 5)]
        [TestCase("A1:C3:B5", 3 * 5)]
        [TestCase("A1:C3:B2", 3 * 3)]
        [TestCase("Sheet1!A1:B2", 4)]
        [TestCase("Sheet1!A1:Sheet1!B2", 4)]
        [TestCase("Sheet1!A1:Sheet1!B2", 4)]
        [TestCase("A1:Sheet1!B2", 4)]
        [TestCase("Sheet1!B2:C5:Sheet1!D3", 12)]
        [TestCase("(Sheet1!A1,A5):B5", 10)]
        [TestCase("B5:(Sheet1!A1,A5)", 10)]
        public void Range_UnifiesReferencesIntoSingleAreas(string referenceFormula, int expectedCellCount)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            ws.Cells("A1:Z100").Value = 1;

            var referenceCells = ws.Evaluate($"SUM({referenceFormula})");
            Assert.AreEqual(expectedCellCount, referenceCells);
        }

        [TestCase("Sheet1!A1:C5")]
        [TestCase("Sheet1!A1:B3:Sheet1!C5")]
        [TestCase("Sheet1!A1:B3:Sheet1!C4:Sheet1!B5:C5")]
        [TestCase("Sheet1!A1:INDEX(Sheet1!A1:C5,5,3)")]
        [TestCase("INDEX(Sheet1!A1:C5,1,1):OFFSET(Sheet1!A1,4,2)")]
        [TestCase("Sheet1!A1:INDIRECT(\"Sheet1!C5\")")]
        public void Range_OfOneOtherSheetHasTheCellsOfThisSheet(string formula)
        {
            using var wb = new XLWorkbook();
            var firstSheet = wb.AddWorksheet("Sheet1");
            firstSheet.Cells("A1:C5").Value = 1;
            var secondSheet = wb.AddWorksheet("Sheet2");
            secondSheet.Cell("A1").FormulaA1 = $"=SUM({formula})";

            Assert.AreEqual(15, secondSheet.Cell("A1").Value);
        }

        [TestCase("Current!A1:Other!B2")]
        [TestCase("A1:Other!B2")]
        [TestCase("A1:(Other!B2,C3)")]
        [TestCase("Other!A1:(Other!B2,C3)")]
        [TestCase("(Other!A1,A5):Other!B2")]
        [TestCase("(Current!A1):Other!B2")]
        [TestCase("Other!A5:(B5)")]
        [TestCase("Other!A:A:B2")]
        [TestCase("Other!A1:B3:C5")]
        [TestCase("INDEX(Other!B1:B3,2):B3")]
        [TestCase("IF(TRUE,Other!B2,B1):INDEX(B1:B3,3)")]
        [Issue("366")]
        public void Range_UnificationAcrossSheetsResultsInValueError(string referenceFormula)
        {
            using var wb = new XLWorkbook();
            var formulaSheet = wb.AddWorksheet("Current");
            wb.AddWorksheet("Other");

            Assert.AreEqual(XLError.IncompatibleValue, formulaSheet.Evaluate($"SUM({referenceFormula})"));
        }

        [TestCase("A1:IF(TRUE,1,)")]
        [TestCase("IF(TRUE,1,):A1")]
        [TestCase("IF(TRUE,\"text\"):A1")]
        [TestCase("IF(TRUE,FALSE):A1")]
        public void Range_OnlyReferencesCanBeRange(string referenceFormula)
        {
            using var wb = new XLWorkbook();
            var sheet = wb.AddWorksheet();

            Assert.AreEqual(XLError.IncompatibleValue, sheet.Evaluate($"SUM({referenceFormula})"));
        }

        #endregion

        #region Reference union

        [TestCase("A1,A2", 2)]
        [TestCase("A1:A3,B1", 4)]
        [TestCase("A1,B1:B3", 4)]
        [TestCase("Other!A1,Other!B1:B2", 30)]
        [TestCase("A1,Current!B1:B2", 3)]
        [TestCase("B2:D3,B2:D3", 12)] // Full overlap
        [TestCase("A1:B3,B1:C3", 12)] // Partial overlap
        [TestCase("Other!A1:B2,Other!B2:C3,Other!E5:Other!F6", 40 + 40 + 40)]
        public void Union_CanJoinRangesOfOneSheet(string formula, int expectedSum)
        {
            using var wb = new XLWorkbook();
            var currentSheet = wb.AddWorksheet("Current");
            currentSheet.Cells("A1:F10").Value = 1;
            var otherSheet = wb.AddWorksheet("Other");
            otherSheet.Cells("A1:F10").Value = 10;

            // Not extra braces, so the comma is interpreted as union and not an extra argument
            var value = currentSheet.Evaluate($"SUM(({formula}))");

            Assert.AreEqual(expectedSum, value);
        }

        [TestCase("A1,Other!A1", "SUM")]
        [TestCase("Other!A1,A1", "SUM")]
        [TestCase("Other!A1,Current!A1", "AREAS")]
        [TestCase("Other!A1,Other!A2,B1", "ROWS")]
        [TestCase("Current:Other!A1,A1", "SUM")]
        [TestCase("A1,Current:Other!A1", "AREAS")]
        [Issue("334")]
        public void Union_of_ranges_on_different_sheets_is_an_error(string union, string function)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Current");
            wb.AddWorksheet("Other");

            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate($"{function}(({union}))"));
            Assert.AreEqual(false, ws.Evaluate($"ISREF(({union}))"));

            // Without a sheet of the formula, the areas need the same sheet name.
            Assert.AreEqual(0, wb.Evaluate("SUM((Other!A1,Other!B2))"));
            Assert.AreEqual(XLError.IncompatibleValue, wb.Evaluate("SUM((Other!A1,Current!B2))"));
        }

        #endregion

        #region Reference intersection

        [TestCase("A1:C3 B2:D4", 4)]
        [TestCase("Areas B2:E3", 4 + 2)]
        [TestCase("A1:B2 Cells", 2)]
        [TestCase("Cells A1:B2 B1:B2", 1)]
        [TestCase("Other!A1:B2 Other!B2:C3", 10)]
        [TestCase("A1:C3 B2", 1)]
        [TestCase("A1:C3 INDEX(B2:D4,1,1)", 1)]
        [Issue("48")]
        public void Intersection_ContainsCellsOfBothOperands(string formula, int expectedSum)
        {
            // The names give operands with more than one area.
            using var wb = CreateIntersectionWorkbook();

            Assert.AreEqual(expectedSum, wb.Worksheet("Current").Evaluate($"SUM({formula})"));
        }

        [TestCase("A1:B2 C3:D4", XLError.NullValue)]
        [TestCase("A1:B2 Other!A1:B2", XLError.IncompatibleValue)]
        [TestCase("OtherAndCurrent A1:B2", XLError.IncompatibleValue)]
        [TestCase("Number A1:B2", XLError.IncompatibleValue)]
        [TestCase("A1:B2 Text", XLError.IncompatibleValue)]
        [TestCase("Error A1:B2", XLError.DivisionByZero)]
        [TestCase("A1:B2 Error", XLError.DivisionByZero)]
        [Issue("48")]
        public void Intersection_WithoutSharedCellsOrOfNonReferenceIsError(string formula, XLError expectedError)
        {
            // No shared cells give #NULL!. Areas on different sheets and a value that is not a reference
            // give #VALUE!. An error operand gives the same error.
            using var wb = CreateIntersectionWorkbook();

            Assert.AreEqual(expectedError, wb.Worksheet("Current").Evaluate($"SUM({formula})"));
        }

        [TestCase("(A1:C3) (B2:D4)", 4)]
        [TestCase("A1:B2 (A1,B2)", 2)]
        [TestCase("(A1:C3,E1:F4) B2:E3", 4 + 2)]
        [TestCase("IF(TRUE,A1:C3) B2:D4", 4)]
        [Issue("58")]
        public void Intersection_AcceptsEachReferenceExpressionAsOperand(string formula, int expectedSum)
        {
            // An operand can be an expression in parentheses, a union in parentheses or a function call.
            using var wb = CreateIntersectionWorkbook();

            Assert.AreEqual(expectedSum, wb.Worksheet("Current").Evaluate($"SUM({formula})"));
        }

        [Test]
        [Issue("58")]
        public void Intersection_WithErrorLiteralOperandIsThatError()
        {
            using var wb = CreateIntersectionWorkbook();

            Assert.AreEqual(XLError.CellReference, wb.Worksheet("Current").Evaluate("SUM(A1:B2 #REF!)"));
        }

        [TestCase("SUM(INDEX(Other!B1:B3,2):Other!B3)", 50, 120)]
        [TestCase("SUM(IF(TRUE,Other!B2,B1):INDEX(Other!B1:B3,3))", 50, 120)]
        [TestCase("SUM((Other!B1,Other!B2):Other!B2:Other!B3)", 60, 130)]
        [Issue("197")]
        public void Range_ChangeOnSheetOfLeftOperandRecalculatesFormula(string formula, double expected, double expectedAfterChange)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet("Sheet1");
            var other = wb.AddWorksheet("Other");
            other.Cell("A1").InsertData(new[] { (1, 10), (2, 20), (3, 30) });
            ws.Cell("F1").FormulaA1 = formula;
            Assert.AreEqual(expected, ws.Cell("F1").Value);

            other.Cell("B3").Value = 100;

            Assert.AreEqual(expectedAfterChange, ws.Cell("F1").Value);
        }

        [Test]
        [Issue("48")]
        public void Intersection_ChangeOfSharedCellRecalculatesFormula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cells("A1:D4").Value = 1;
            var cell = ws.Cell("F1");
            cell.FormulaA1 = "SUM(A1:C3 B2:D4)";
            Assert.AreEqual(4, cell.Value);

            ws.Cell("C3").Value = 10;

            Assert.AreEqual(13, cell.Value);
        }

        private static XLWorkbook CreateIntersectionWorkbook()
        {
            var wb = new XLWorkbook();
            var currentSheet = wb.AddWorksheet("Current");
            currentSheet.Cells("A1:F10").Value = 1;
            var otherSheet = wb.AddWorksheet("Other");
            otherSheet.Cells("A1:F10").Value = 10;
            wb.DefinedNames.Add("Areas", "Current!$A$1:$C$3,Current!$E$1:$F$4");
            wb.DefinedNames.Add("Cells", "Current!$A$1,Current!$B$2");
            wb.DefinedNames.Add("OtherAndCurrent", "Other!$A$1,Current!$A$1");
            wb.DefinedNames.Add("Number", "1");
            wb.DefinedNames.Add("Text", "\"text\"");
            wb.DefinedNames.Add("Error", "#DIV/0!");
            return wb;
        }

        #endregion

        #region 3D reference

        [TestCase("SUM(Sheet1:Sheet3!A1)", 1 + 2 + 3)]
        [TestCase("SUM(Sheet1:Sheet3!A1:B2)", 11 + 22 + 33)]
        [TestCase("SUM(Sheet2:Sheet2!A1:B2)", 22)]
        [TestCase("SUM(Sheet3:Sheet1!A1)", 1 + 2 + 3)] // Reverse order uses the same sheets
        [TestCase("SUM('Sheet 4:Sheet2'!A1)", 2 + 3 + 4)]
        [TestCase("COUNT(Sheet1:Sheet3!A1:B2)", 6)]
        [TestCase("AVERAGE(Sheet1:Sheet3!A1)", 2)]
        [TestCase("MAX(Sheet1:Sheet3!B2)", 30)]
        [TestCase("MIN('Sheet2:Sheet 4'!B2)", 20)]
        public void ThreeDReference_HasAreaInEachSheetFromFirstToLast(string formula, double expectedValue)
        {
            using var wb = CreateThreeDWorkbook();

            Assert.AreEqual(expectedValue, wb.Worksheet("Sheet1").Evaluate(formula));
        }

        [Test]
        public void ThreeDReference_UsesOrderOfSheetsInWorkbook()
        {
            using var wb = CreateThreeDWorkbook();
            wb.Worksheet("Sheet3").Position = 1;

            // Sheet order is Sheet3, Sheet1, Sheet2, Sheet 4
            Assert.AreEqual(3 + 1, wb.Worksheet("Sheet1").Evaluate("SUM(Sheet3:Sheet1!A1)"));
            Assert.AreEqual(1 + 2, wb.Worksheet("Sheet1").Evaluate("SUM(Sheet1:Sheet2!A1)"));
        }

        [TestCase("SUM(Sheet1:Missing!A1)")]
        [TestCase("SUM(Missing:Sheet1!A1)")]
        [TestCase("Sheet1:Missing!A1")]
        public void ThreeDReference_WithMissingSheetIsReferenceError(string formula)
        {
            using var wb = CreateThreeDWorkbook();

            Assert.AreEqual(XLError.CellReference, wb.Worksheet("Sheet1").Evaluate(formula));
        }

        [Test]
        public void ThreeDReference_CantBeUsedAsScalar()
        {
            using var wb = CreateThreeDWorkbook();

            Assert.AreEqual(XLError.CellReference, wb.Worksheet("Sheet1").Evaluate("Sheet1:Sheet3!A1+1"));
        }

        [Test]
        public void ThreeDReference_ChangeOnAnySheetRecalculatesFormula()
        {
            using var wb = CreateThreeDWorkbook();
            var cell = wb.Worksheet("Sheet 4").Cell("D1");
            cell.FormulaA1 = "SUM(Sheet1:Sheet3!A1)";
            Assert.AreEqual(6, cell.Value);

            wb.Worksheet("Sheet2").Cell("A1").Value = 100;

            Assert.AreEqual(1 + 100 + 3, cell.Value);
        }

        [Test]
        public void ThreeDReference_MoveOfSheetRecalculatesFormula()
        {
            using var wb = CreateThreeDWorkbook();
            var cell = wb.Worksheet("Sheet 4").Cell("D1");
            cell.FormulaA1 = "SUM(Sheet1:Sheet2!A1)";
            Assert.AreEqual(1 + 2, cell.Value);

            // Sheet order is Sheet1, Sheet3, Sheet2, Sheet 4
            wb.Worksheet("Sheet3").Position = 2;

            Assert.AreEqual(1 + 3 + 2, cell.Value);
        }

        private static XLWorkbook CreateThreeDWorkbook()
        {
            var wb = new XLWorkbook();
            foreach (var (name, value) in new[] { ("Sheet1", 1), ("Sheet2", 2), ("Sheet3", 3), ("Sheet 4", 4) })
            {
                var ws = wb.AddWorksheet(name);
                ws.Cell("A1").Value = value;
                ws.Cell("B2").Value = 10 * value;
            }

            return wb;
        }

        #endregion
    }
}
