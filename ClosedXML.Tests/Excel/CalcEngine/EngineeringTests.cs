using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    [SetCulture("en-US")]
    public class EngineeringTests
    {
        [TestCase("BIN2DEC(1100100)", 100)]
        [TestCase("BIN2DEC(1111111111)", -1)]
        [TestCase("BIN2DEC(\"\")", 0)]
        [TestCase("HEX2DEC(\"A5\")", 165)]
        [TestCase("HEX2DEC(\"a5\")", 165)]
        [TestCase("HEX2DEC(\"FFFFFFFF5B\")", -165)]
        [TestCase("HEX2DEC(\"3DA408B9\")", 1034160313)]
        [TestCase("HEX2DEC(\"8000000000\")", -549755813888)]
        [TestCase("HEX2DEC(\"7FFFFFFFFF\")", 549755813887)]
        [TestCase("OCT2DEC(54)", 44)]
        [TestCase("OCT2DEC(7777777533)", -165)]
        public void Text_with_digits_is_converted_to_decimal(string formula, double expected)
        {
            Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)expected));
        }

        [TestCase("DEC2BIN(9,4)", "1001")]
        [TestCase("DEC2BIN(9.9,4.9)", "1001")] // The number and the places are truncated
        [TestCase("DEC2BIN(-100)", "1110011100")]
        [TestCase("DEC2BIN(-100,2)", "1110011100")] // Places have no effect on a negative number
        [TestCase("DEC2BIN(511)", "111111111")]
        [TestCase("DEC2BIN(-512)", "1000000000")]
        [TestCase("DEC2BIN(0)", "0")]
        [TestCase("DEC2BIN(1,10)", "0000000001")]
        [TestCase("DEC2HEX(100,4)", "0064")]
        [TestCase("DEC2HEX(-54)", "FFFFFFFFCA")]
        [TestCase("DEC2HEX(28)", "1C")]
        [TestCase("DEC2OCT(58,3)", "072")]
        [TestCase("DEC2OCT(-100)", "7777777634")]
        [TestCase("BIN2HEX(11111011,4)", "00FB")]
        [TestCase("BIN2HEX(1111111111)", "FFFFFFFFFF")]
        [TestCase("BIN2OCT(1001,3)", "011")]
        [TestCase("HEX2BIN(\"F\",8)", "00001111")]
        [TestCase("HEX2BIN(\"B7\")", "10110111")]
        [TestCase("HEX2BIN(\"FFFFFFFFFF\")", "1111111111")]
        [TestCase("HEX2OCT(\"3B4E\")", "35516")]
        [TestCase("OCT2BIN(3,3)", "011")]
        [TestCase("OCT2BIN(7777777000)", "1000000000")]
        [TestCase("OCT2HEX(7777777533)", "FFFFFFFF5B")]
        public void Number_is_converted_to_other_numeral_system(string formula, string expected)
        {
            Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)expected));
        }

        [TestCase("BIN2DEC(12)", XLError.NumberInvalid)] // 2 is not a binary digit
        [TestCase("BIN2DEC(1.1)", XLError.NumberInvalid)]
        [TestCase("BIN2DEC(-1)", XLError.NumberInvalid)]
        [TestCase("BIN2DEC(\"11111111111\")", XLError.NumberInvalid)] // 11 digits
        [TestCase("BIN2DEC(TRUE)", XLError.IncompatibleValue)]
        [TestCase("BIN2DEC(#N/A)", XLError.NoValueAvailable)]
        [TestCase("HEX2DEC(\"G\")", XLError.NumberInvalid)]
        [TestCase("DEC2BIN(512)", XLError.NumberInvalid)]
        [TestCase("DEC2BIN(-513)", XLError.NumberInvalid)]
        [TestCase("DEC2HEX(549755813888)", XLError.NumberInvalid)]
        [TestCase("DEC2HEX(1E+300)", XLError.NumberInvalid)]
        [TestCase("DEC2HEX(64,1)", XLError.NumberInvalid)] // The result needs two digits
        [TestCase("DEC2BIN(1,0)", XLError.NumberInvalid)]
        [TestCase("DEC2BIN(1,11)", XLError.NumberInvalid)]
        [TestCase("DEC2BIN(\"text\")", XLError.IncompatibleValue)]
        [TestCase("DEC2BIN(1,\"text\")", XLError.IncompatibleValue)]
        [TestCase("DEC2BIN(TRUE)", XLError.IncompatibleValue)]
        [TestCase("HEX2BIN(\"200\")", XLError.NumberInvalid)]
        [TestCase("HEX2BIN(\"FFFFFFFDFF\")", XLError.NumberInvalid)]
        public void Invalid_number_or_places_is_error(string formula, XLError expected)
        {
            Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)expected));
        }

        [TestCase("CONVERT(1,\"lbm\",\"kg\")", 0.45359237)]
        [TestCase("CONVERT(68,\"F\",\"C\")", 20)]
        [TestCase("CONVERT(6,\"C\",\"F\")", 42.8)]
        [TestCase("CONVERT(6,\"tsp\",\"tbs\")", 2)]
        [TestCase("CONVERT(6,\"gal\",\"l\")", 22.712470704)]
        [TestCase("CONVERT(6,\"mi\",\"km\")", 9.656064)]
        [TestCase("CONVERT(6,\"km\",\"mi\")", 3.728227153424)]
        [TestCase("CONVERT(6,\"in\",\"ft\")", 0.5)]
        [TestCase("CONVERT(6,\"cm\",\"in\")", 2.362204724409)]
        [TestCase("CONVERT(CONVERT(100,\"ft\",\"m\"),\"ft\",\"m\")", 9.290304)]
        [TestCase("CONVERT(0,\"K\",\"C\")", -273.15)]
        [TestCase("CONVERT(1,\"kK\",\"K\")", 1000)]
        [TestCase("CONVERT(491.67,\"Rank\",\"Reau\")", 0)]
        [TestCase("CONVERT(80,\"Reau\",\"fah\")", 212)]
        [TestCase("CONVERT(1,\"sg\",\"kg\")", 14.593902937206)]
        [TestCase("CONVERT(1,\"HP\",\"W\")", 745.699871582270)]
        [TestCase("CONVERT(1,\"psi\",\"Pa\")", 6894.757293168)]
        [TestCase("CONVERT(1,\"us_acre\",\"m2\")", 4046.872609874252)]
        [TestCase("CONVERT(1,\"uk_acre\",\"m^2\")", 4046.8564224)]
        [TestCase("CONVERT(1,\"km2\",\"m2\")", 1000000)] // The prefix applies to the length
        [TestCase("CONVERT(1,\"m3\",\"l\")", 1000)]
        [TestCase("CONVERT(1,\"cm3\",\"ml\")", 1)]
        [TestCase("CONVERT(1,\"dam\",\"m\")", 10)]
        [TestCase("CONVERT(1,\"em\",\"m\")", 10)]
        [TestCase("CONVERT(1,\"kbyte\",\"bit\")", 8000)]
        [TestCase("CONVERT(1,\"kibyte\",\"byte\")", 1024)]
        [TestCase("CONVERT(1,\"cal\",\"J\")", 4.1868)] // A calorie, not the prefix c and a unit al
        [TestCase("CONVERT(1,\"kn\",\"m/h\")", 1852)]
        [TestCase("CONVERT(1,\"yr\",\"day\")", 365.25)]
        [TestCase("CONVERT(\"5\",\"m\",\"m\")", 5)]
        public void Convert_changes_unit(string formula, double expected)
        {
            Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1E-9));
        }

        [Issue("20")]
        [TestCase("BITAND(1,5)", 1)]
        [TestCase("BITAND(13,25)", 9)]
        [TestCase("BITAND(2^48-1,2^47)", 140737488355328)]
        [TestCase("BITOR(23,10)", 31)]
        [TestCase("BITOR(\"23\",10)", 31)]
        [TestCase("BITXOR(5,3)", 6)]
        [TestCase("BITXOR(2^48-1,2^48-1)", 0)]
        [TestCase("BITLSHIFT(4,2)", 16)]
        [TestCase("BITLSHIFT(4,-2)", 1)] // A negative shift has the other direction
        [TestCase("BITLSHIFT(5,-53)", 0)]
        [TestCase("BITLSHIFT(1,47)", 140737488355328)]
        [TestCase("BITLSHIFT(1,49)", 0)] // No bit stays in the 48 bits of the result
        [TestCase("BITLSHIFT(2^48-1,53)", 0)]
        [TestCase("BITLSHIFT(0,60)", 0)]
        [TestCase("BITLSHIFT(1,1.9)", 2)] // The shift is truncated
        [TestCase("BITLSHIFT(1,0.5)", 1)]
        [TestCase("BITLSHIFT(1,-0.9)", 1)]
        [TestCase("BITLSHIFT(1,-1.9)", 0)]
        [TestCase("BITRSHIFT(6,-1.5)", 12)]
        [TestCase("BITRSHIFT(1,-53)", 0)]
        [TestCase("BITLSHIFT(,1)", 0)]
        [TestCase("BITRSHIFT(13,2)", 3)]
        [TestCase("BITRSHIFT(13,-2)", 52)]
        [TestCase("BITRSHIFT(2^48-1,47)", 1)]
        [TestCase("DELTA(5,4)", 0)]
        [TestCase("DELTA(5,5)", 1)]
        [TestCase("DELTA(0.5,0)", 0)]
        [TestCase("DELTA(0)", 1)]
        [TestCase("DELTA(2)", 0)]
        [TestCase("DELTA(Z1,Z1)", 1)] // Z1 is a blank cell
        [TestCase("DELTA(\"5\",5)", 1)]
        [TestCase("GESTEP(5,4)", 1)]
        [TestCase("GESTEP(5,5)", 1)]
        [TestCase("GESTEP(-4,-5)", 1)]
        [TestCase("GESTEP(-1)", 0)]
        [TestCase("GESTEP(0)", 1)]
        [TestCase("GESTEP(4,5)", 0)]
        [TestCase("SUM(GESTEP({1,2,3},2))", 2)]
        public void Bits_and_comparison_functions(string formula, double expected)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").SetDynamicFormulaA1(formula);
            Assert.That(ws.Cell("A1").Value, Is.EqualTo((XLCellValue)expected));
        }

        [Issue("20")]
        [TestCase("BITAND(-1,1)", XLError.NumberInvalid)]
        [TestCase("BITAND(1.5,1)", XLError.NumberInvalid)]
        [TestCase("BITAND(2^48,1)", XLError.NumberInvalid)]
        [TestCase("BITAND(1,-1)", XLError.NumberInvalid)]
        [TestCase("BITOR(1E300,1)", XLError.NumberInvalid)]
        [TestCase("BITXOR(\"text\",1)", XLError.IncompatibleValue)]
        [TestCase("BITXOR(1,#N/A)", XLError.NoValueAvailable)]
        [TestCase("BITLSHIFT(1,54)", XLError.NumberInvalid)]
        [TestCase("BITLSHIFT(1,-54)", XLError.NumberInvalid)]
        [TestCase("BITLSHIFT(-1,1)", XLError.NumberInvalid)]
        [TestCase("BITLSHIFT(1,1E300)", XLError.NumberInvalid)]
        [TestCase("BITLSHIFT(1,48)", XLError.NumberInvalid)] // The result has more than 48 bits
        [TestCase("BITLSHIFT(255,47)", XLError.NumberInvalid)]
        [TestCase("BITLSHIFT(1.5,1)", XLError.NumberInvalid)]
        [TestCase("BITRSHIFT(1,-48)", XLError.NumberInvalid)]
        [TestCase("BITRSHIFT(1,54)", XLError.NumberInvalid)]
        [TestCase("BITRSHIFT(2^48,1)", XLError.NumberInvalid)]
        [TestCase("BITRSHIFT(\"text\",1)", XLError.IncompatibleValue)]
        [TestCase("DELTA(\"text\")", XLError.IncompatibleValue)]
        [TestCase("DELTA(TRUE,1)", XLError.IncompatibleValue)]
        [TestCase("DELTA(,1)", XLError.NoValueAvailable)] // An omitted argument is not a blank cell
        [TestCase("GESTEP(,1)", XLError.NoValueAvailable)]
        [TestCase("DELTA(1,#DIV/0!)", XLError.DivisionByZero)]
        [TestCase("GESTEP(\"text\")", XLError.IncompatibleValue)]
        [TestCase("GESTEP(1,\"text\")", XLError.IncompatibleValue)]
        [TestCase("GESTEP(TRUE)", XLError.IncompatibleValue)]
        public void Bits_and_comparison_functions_return_error(string formula, XLError expected)
        {
            Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)expected));
        }

        [Issue("20")]
        [Test]
        public void Only_functions_of_excel_2013_have_prefix_in_file()
        {
            // Excel 2010 has the precise functions, and Excel 2013 has the others.
            string[] futureFormulas =
            [
                "BITAND(1,5)", "BITLSHIFT(4,2)", "BITOR(23,10)", "BITRSHIFT(13,2)", "BITXOR(5,3)", "ERF.PRECISE(1)", "ERFC.PRECISE(1)",
                "IMCOSH(\"i\")", "IMCOT(\"i\")", "IMCSC(\"i\")", "IMCSCH(\"i\")", "IMSEC(\"i\")", "IMSECH(\"i\")", "IMSINH(\"i\")",
                "IMTAN(\"i\")",
            ];
            string[] formulas =
            [
                "AREAS(Z1)", "BAHTTEXT(1)", "BESSELI(1,1)", "BESSELJ(1,1)", "BESSELK(1,1)", "BESSELY(1,1)", "CELL(\"row\",Z1)", "COMPLEX(1,1)",
                "DELTA(1)", "ECMA.CEILING(1.5,1)", "ERF(1)", "ERFC(1)", "FINDB(\"a\",\"a\")", "GESTEP(1)", "IMABS(\"i\")", "IMAGINARY(\"i\")",
                "IMARGUMENT(\"i\")", "IMCONJUGATE(\"i\")", "IMCOS(\"i\")", "IMDIV(\"i\",2)", "IMEXP(\"i\")", "IMLN(\"i\")",
                "IMLOG10(\"i\")", "IMLOG2(\"i\")", "IMPOWER(\"i\",2)", "IMPRODUCT(\"i\",2)", "IMREAL(\"i\")", "IMSIN(\"i\")",
                "IMSQRT(\"i\")", "IMSUB(\"i\",2)", "IMSUM(\"i\",2)", "INFO(\"recalc\")", "ISO.CEILING(1.5)", "LEFTB(\"a\")", "LENB(\"a\")",
                "MIDB(\"a\",1,1)", "REPLACEB(\"a\",1,1,\"b\")", "RIGHTB(\"a\")", "SEARCHB(\"a\",\"a\")",
            ];
            var allFormulas = futureFormulas.Concat(formulas).ToArray();
            var expected = futureFormulas.Select(formula => "_xlfn." + formula).Concat(formulas).ToArray();
            using var stream = new MemoryStream();
            var values = new XLCellValue[allFormulas.Length];
            using (var wb = new XLWorkbook())
            {
                var ws = wb.AddWorksheet();
                for (var i = 0; i < allFormulas.Length; ++i)
                {
                    var cell = ws.Cell(i + 1, 1);
                    cell.FormulaA1 = allFormulas[i];
                    Assert.AreEqual(expected[i], cell.FormulaA1);
                    values[i] = cell.Value;
                    Assert.IsFalse(values[i].IsError, allFormulas[i]);
                }

                wb.SaveAs(stream, validate: true, evaluateFormulae: true);
            }

            using var loaded = new XLWorkbook(stream);
            loaded.RecalculateAllFormulas();
            var cells = loaded.Worksheet(1).Column(1).CellsUsed().ToArray();
            CollectionAssert.AreEqual(expected, cells.Select(cell => cell.FormulaA1));
            CollectionAssert.AreEqual(values, cells.Select(cell => cell.Value));
        }

        [TestCase("CONVERT(2.5,\"ft\",\"sec\")", XLError.NoValueAvailable)] // Different quantities
        [TestCase("CONVERT(1,\"nothing\",\"m\")", XLError.NoValueAvailable)]
        [TestCase("CONVERT(1,\"m\",\"\")", XLError.NoValueAvailable)]
        [TestCase("CONVERT(1,\"M\",\"m\")", XLError.NoValueAvailable)] // The names are case-sensitive
        [TestCase("CONVERT(1,\"kft\",\"m\")", XLError.NoValueAvailable)] // Not a metric unit
        [TestCase("CONVERT(1,\"kim\",\"m\")", XLError.NoValueAvailable)] // A meter has no binary prefix
        [TestCase("CONVERT(TRUE,\"m\",\"m\")", XLError.IncompatibleValue)]
        [TestCase("CONVERT(\"text\",\"m\",\"m\")", XLError.IncompatibleValue)]
        [TestCase("CONVERT(1,#DIV/0!,\"m\")", XLError.DivisionByZero)]
        [TestCase("CONVERT(1,\"m\",#DIV/0!)", XLError.DivisionByZero)]
        public void Convert_error(string formula, XLError expected)
        {
            Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)expected));
        }
    }
}
