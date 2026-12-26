using System;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class ComplexNumberFunctionTests
{
    [TestCase("COMPLEX(3,4)", "3+4i")]
    [TestCase("COMPLEX(3,4,\"j\")", "3+4j")]
    [TestCase("COMPLEX(0,1)", "i")]
    [TestCase("COMPLEX(1,0)", "1")]
    [TestCase("IMCONJUGATE(\"3+4i\")", "3-4i")]
    [TestCase("IMCOS(\"1+i\")", "0.833730025131149-0.988897705762865i")]
    [TestCase("IMCOSH(\"4+3i\")", "-27.0349456030742+3.85115333481178i")]
    [TestCase("IMCSC(\"4+3i\")", "-0.0754898329158637+0.0648774713706355i")]
    [TestCase("IMCSCH(\"4+3i\")", "-0.036275889628626-0.0051744731840194i")]
    [TestCase("IMDIV(\"-238+240i\",\"10+24i\")", "5+12i")]
    [TestCase("IMEXP(\"1+i\")", "1.46869393991589+2.28735528717884i")]
    [TestCase("IMLN(\"3+4i\")", "1.6094379124341+0.927295218001612i")]
    [TestCase("IMLOG10(\"3+4i\")", "0.698970004336019+0.402719196273373i")]
    [TestCase("IMLOG2(\"3+4i\")", "2.32192809488736+1.33780421245098i")]
    [TestCase("IMPOWER(\"2+3i\",3)", "-46+9.00000000000001i")]
    [TestCase("IMPRODUCT(\"3+4i\",\"5-3i\")", "27+11i")]
    [TestCase("IMPRODUCT(\"1+2i\",30)", "30+60i")]
    [TestCase("IMSECH(\"4+3i\")", "-0.0362534969158689-0.00516434460775318i")]
    [TestCase("IMSIN(\"4+3i\")", "-7.61923172032141-6.548120040911i")]
    [TestCase("IMSINH(\"4+3i\")", "-27.0168132580039+3.85373803791938i")]
    [TestCase("IMSQRT(\"1+i\")", "1.09868411346781+0.455089860562227i")]
    [TestCase("IMSUB(\"13+4i\",\"5+3i\")", "8+i")]
    [TestCase("IMSUM(\"3+6i\",\"5-2i\")", "8+4i")]
    [TestCase("IMTAN(\"4+3i\")", "0.00490825806749606+1.00070953606723i")]
    public void Example_of_documentation(string formula, string expected)
    {
        Assert.That(Evaluate(formula), Is.EqualTo((XLCellValue)expected));
    }

    [TestCase("IMCOT(\"4+3i\")", "0.00490118239430447-0.999266927805902i")]
    [TestCase("IMSEC(\"4+3i\")", "-0.0652940278579471-0.0752249603027732i")]
    public void Example_of_documentation_can_have_different_last_digit(string formula, string expected)
    {
        // The result of Excel has a rounding error in the last digit.
        Assert.That((double)Evaluate($"IMABS(IMSUB({formula},\"{expected}\"))"), Is.EqualTo(0).Within(2E-15));
    }

    // The value of an intermediate step is larger than the largest number. At least one part of each result is above 1E308,
    // so the text of the result is not a number for another function.
    [TestCase("IMEXP(\"709.9+0.8i\")", "1.40832437478")]
    [TestCase("IMSIN(\"1-710.5i\")", "1.54966756076")]
    public void Result_near_the_largest_number_is_not_an_error(string formula, string expectedDigits)
    {
        Assert.That(Evaluate(formula).GetText(), Does.Match($@"^{Regex.Escape(expectedDigits)}\d*E\+308[+-][\d.]+E\+30[78]i$"));
        Assert.AreEqual(XLError.NumberInvalid, Evaluate($"IMABS({formula})"));
    }

    // The value of an intermediate step is larger than the largest number.
    [TestCase("IMCOS(\"709.5i\")", "6.77493159657316E+307")]
    [TestCase("IMPOWER(\"9E307+9E307i\",0.5)", "1.04230326828035E+154+4.31736149827522E+153i")]
    public void Large_result_is_not_an_error(string formula, string expected)
    {
        Assert.That((double)Evaluate($"IMABS(IMSUB(IMDIV({formula},\"{expected}\"),1))"), Is.EqualTo(0).Within(1E-13));
    }

    [TestCase("IMABS(\"5+12i\")", 13)]
    [TestCase("IMABS(\"1E200+1E200i\")", 1.4142135623730951e200)]
    [TestCase("IMABS(-3)", 3)]
    [TestCase("IMABS(Z1)", 0)]
    [TestCase("IMAGINARY(\"3+4i\")", 4)]
    [TestCase("IMAGINARY(\"0-j\")", -1)]
    [TestCase("IMAGINARY(4)", 0)]
    [TestCase("IMARGUMENT(\"3+4i\")", 0.92729521800161219)]
    [TestCase("IMARGUMENT(-1)", 3.1415926535897931)]
    [TestCase("IMREAL(\"6-9i\")", 6)]
    [TestCase("IMREAL(\"9i\")", 0)]
    public void Part_of_complex_number_is_number(string formula, double expected)
    {
        Assert.That((double)Evaluate(formula), Is.EqualTo(expected).Within(1E-13).Percent);
    }

    [TestCase("COMPLEX(0,0)", "0")]
    [TestCase("COMPLEX(0,-1)", "-i")]
    [TestCase("COMPLEX(-1,-1)", "-1-i")]
    [TestCase("COMPLEX(2,0,\"j\")", "2")]
    [TestCase("COMPLEX(1.5,-0.25,\"j\")", "1.5-0.25j")]
    [TestCase("COMPLEX(1/3,1E-20)", "0.333333333333333+1E-20i")]
    [TestCase("COMPLEX(1E300,-1E300)", "1E+300-1E+300i")]
    [TestCase("COMPLEX(1,2,\"\")", "1+2i")]
    [TestCase("COMPLEX(\"3\",\"4\")", "3+4i")]
    [TestCase("COMPLEX(Z1,1,Z1)", "i")] // Z1 is a blank cell
    [TestCase("COMPLEX(1,1,)", "1+i")]
    [TestCase("IMSUM(\"i\")", "i")]
    [TestCase("IMSUM(\"-j\")", "-j")]
    [TestCase("IMSUM(\"+i\")", "i")]
    [TestCase("IMSUM(\"-2.5e-3-.5E+2i\")", "-0.0025-50i")]
    [TestCase("IMSUM(\"1.+2.i\")", "1+2i")]
    [TestCase("IMSUM(\"+5\")", "5")]
    [TestCase("IMSUM(5)", "5")]
    [TestCase("IMSUM(Z1)", "0")]
    [TestCase("IMSUM(Z1:Z3,\"2i\")", "2i")]
    [TestCase("IMSUM({1,\"2i\";\"3+i\",4})", "8+3i")]
    [TestCase("IMSUM(A1:A3)", "4+6i")]
    [TestCase("IMSUM(A1:A3,3,\"-6i\")", "7")]
    [TestCase("IMPRODUCT(A1:A3)", "-8+12i")]
    [TestCase("IMPRODUCT(\"2i\",Z1)", "0")]
    [TestCase("IMPRODUCT(A1:A4)", "0")] // A4 is a blank cell
    [TestCase("IMPRODUCT(Z1)", "0")]
    [TestCase("IMPRODUCT({2,\"i\";3,1})", "6i")]
    [TestCase("IMPOWER(IFERROR(Z1,1),2)", "0")]
    [TestCase("IMSUM(\" 3 + 4 i \")", "3+4i")] // A space can be next to a number and a sign
    [TestCase("IMSUM(\"3 + i\")", "3+i")]
    [TestCase("IMSUM(\"3+-4i\")", "3-4i")] // The second number can have a sign of its own
    [TestCase("IMSUM(\"3--4i\")", "3+4i")]
    [TestCase("IMSUM(\"3 - + 4i\")", "3-4i")]
    [TestCase("IMSUM(\"3+-i\")", "3-i")]
    [TestCase("IMPRODUCT(\"i\",\"i\")", "-1")]
    [TestCase("IMPRODUCT(\"5+j\")", "5+j")]
    [TestCase("IMSUB(1,\"j\")", "1-j")]
    [TestCase("IMSUB(\"1+j\",1)", "j")]
    [TestCase("IMSUB(Z1,\"1+i\")", "-1-i")]
    [TestCase("IMCONJUGATE(5)", "5")]
    [TestCase("IMDIV(\"1E200+1E200i\",\"1E200+1E200i\")", "1")]
    [TestCase("IMDIV(0,\"5+i\")", "0")]
    [TestCase("IMDIV(\"4+2i\",2)", "2+i")]
    [TestCase("IMDIV(\"1E-307i\",\"1E-307\")", "i")]
    [TestCase("IMSQRT(-4)", "2i")]
    [TestCase("IMSQRT(\"-4i\")", "1.4142135623731-1.41421356237309i")]
    [TestCase("IMSQRT(0)", "0")]
    [TestCase("IMSQRT(\"-1E300\")", "1E+150i")]
    [TestCase("IMPOWER(\"i\",2)", "-1+1.22464679914735E-16i")]
    [TestCase("IMPOWER(\"0\",2)", "0")]
    [TestCase("IMPOWER(\"4\",0.5)", "2")]
    [TestCase("IMPOWER(\"3+4i\",0)", "1")]
    [TestCase("IMEXP(0)", "1")]
    [TestCase("IMLN(-1)", "3.14159265358979i")]
    [TestCase("IMLN(\"9E307+9E307i\")", "709.437421716788+0.785398163397448i")]
    [TestCase("IMLN(\"3E-308+3E-308i\")", "-707.751022763218+0.785398163397448i")]
    [TestCase("IMLOG10(1000)", "3")]
    [TestCase("IMLOG2(8)", "3")]
    [TestCase("IMTAN(\"1+800i\")", "i")]
    [TestCase("IMTAN(\"1+20.5i\")", "2.84224950638799E-18+i")]
    [TestCase("IMTAN(1)", "1.5574077246549")]
    [TestCase("IMCOT(\"1-800i\")", "i")]
    [TestCase("IMCOT(1)", "0.642092615934331")]
    [TestCase("IMCOT(\"1E-200+1E-200i\")", "5E+199-5E+199i")]
    [TestCase("IMCSC(\"1+800i\")", "0")]
    [TestCase("IMCSC(\"1+30i\")", "1.57483364301019E-13-1.0111890535018E-13i")]
    [TestCase("IMCSC(\"1-30i\")", "1.57483364301019E-13+1.0111890535018E-13i")]
    [TestCase("IMSEC(\"1+30i\")", "1.0111890535018E-13+1.57483364301019E-13i")]
    [TestCase("IMSEC(0)", "1")]
    [TestCase("IMSECH(\"30+i\")", "1.0111890535018E-13-1.57483364301019E-13i")]
    [TestCase("IMCSCH(\"30+i\")", "1.0111890535018E-13-1.57483364301019E-13i")]
    [TestCase("IMCOSH(0)", "1")]
    [TestCase("IMSINH(0)", "0")]
    [TestCase("IMSINH(\"-j\")", "-0.841470984807897j")]
    public void Result_is_text(string formula, string expected)
    {
        Assert.That(Evaluate(formula), Is.EqualTo((XLCellValue)expected));
    }

    [TestCase("COMPLEX(1,2,\"k\")", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(1,2,\"I\")", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(,2)", XLError.NoValueAvailable)] // An omitted argument is not a blank cell
    [TestCase("COMPLEX(2,)", XLError.NoValueAvailable)]
    [TestCase("IMSUM(,1)", XLError.NoValueAvailable)]
    [TestCase("IMPRODUCT(,\"2i\")", XLError.NoValueAvailable)]
    [TestCase("IMSUB(,1)", XLError.NoValueAvailable)]
    [TestCase("IMDIV(,1)", XLError.NoValueAvailable)]
    [TestCase("IMPOWER(,2)", XLError.NoValueAvailable)]
    [TestCase("COMPLEX(1,2,TRUE)", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(\"text\",2)", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(1,\"text\")", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(TRUE,2)", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(1,TRUE)", XLError.IncompatibleValue)]
    [TestCase("COMPLEX(#DIV/0!,2)", XLError.DivisionByZero)]
    [TestCase("COMPLEX(1,2,#N/A)", XLError.NoValueAvailable)]
    [TestCase("IMABS(\"\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"text\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3+4\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3+4k\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"1 3+4i\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"  \")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3 +\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3+-\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"i3\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"4i+3\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3+4ii\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3+--4i\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"+\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\".\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"1e\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"1,000\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"1E999\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"1E999+i\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"NaN\")", XLError.NumberInvalid)]
    [TestCase("IMABS(\"3+4I\")", XLError.NumberInvalid)] // The suffix has a lower case
    [TestCase("IMABS(\"3+4J\")", XLError.NumberInvalid)]
    [TestCase("IMABS(TRUE)", XLError.IncompatibleValue)]
    [TestCase("IMABS(#DIV/0!)", XLError.DivisionByZero)]
    [TestCase("IMABS(\"1.5E307+1.5E308i\")", XLError.NumberInvalid)]
    [TestCase("IMARGUMENT(0)", XLError.DivisionByZero)]
    [TestCase("IMDIV(\"1+i\",0)", XLError.NumberInvalid)]
    [TestCase("IMDIV(\"1+i\",\"1+j\")", XLError.NumberInvalid)]
    [TestCase("IMDIV(\"x\",1)", XLError.NumberInvalid)]
    [TestCase("IMDIV(1,\"x\")", XLError.NumberInvalid)]
    [TestCase("IMDIV(1E300,1E-300)", XLError.NumberInvalid)]
    [TestCase("IMSUB(\"1+i\",\"1+j\")", XLError.NumberInvalid)]
    [TestCase("IMSUM(\"1+i\",2,\"1+j\")", XLError.IncompatibleValue)]
    [TestCase("IMSUM(\"1+i\",TRUE)", XLError.IncompatibleValue)]
    [TestCase("IMSUM(1,\"x\")", XLError.NumberInvalid)]
    [TestCase("IMSUM(1,#N/A)", XLError.NoValueAvailable)]
    [TestCase("IMSUM(\"1.5E308\",\"1.5E308\")", XLError.NumberInvalid)]
    [TestCase("IMSUM(B1:B2)", XLError.IncompatibleValue)] // A cell with a logical value
    [TestCase("IMPRODUCT(\"1E200\",\"1E200\")", XLError.NumberInvalid)]
    [TestCase("IMPRODUCT((A1,A2))", XLError.IncompatibleValue)] // Excel does not accept a union
    [TestCase("IMSUM(1,(A1,A2))", XLError.IncompatibleValue)]
    [TestCase("IMLN(0)", XLError.NumberInvalid)]
    [TestCase("IMLOG10(0)", XLError.NumberInvalid)]
    [TestCase("IMLOG2(0)", XLError.NumberInvalid)]
    [TestCase("IMCOT(0)", XLError.NumberInvalid)]
    [TestCase("IMCSC(0)", XLError.NumberInvalid)]
    [TestCase("IMCSCH(0)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(0,0)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(0,-1)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"2+i\",TRUE)", XLError.IncompatibleValue)]
    [TestCase("IMPOWER(\"2+i\",\"x\")", XLError.IncompatibleValue)]
    [TestCase("IMPOWER(\"x\",2)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(2,1E308)", XLError.NumberInvalid)]
    [TestCase("IMEXP(1000)", XLError.NumberInvalid)]
    [TestCase("IMSIN(\"800i\")", XLError.NumberInvalid)]
    [TestCase("IMCOSH(\"-800\")", XLError.NumberInvalid)]
    [TestCase("IMSUM({1,\"2i\";\"3+j\",4})", XLError.IncompatibleValue)]
    public void Invalid_argument_is_error(string formula, XLError expected)
    {
        Assert.That(Evaluate(formula), Is.EqualTo((XLCellValue)expected));
    }

    // A sheet has 17 billion cells, so the functions must not read the blank cells.
    [TestCase("IMPRODUCT(Data!A1:XFD1048576)", "0")]
    [TestCase("IMPRODUCT(2,Data!A:A)", "0")]
    [TestCase("IMPRODUCT(Data!B1:B2,Data!XFD1048576)", "8i")]
    [TestCase("IMSUM(Data!A1:XFD1048576)", "6+2i")]
    [TestCase("IFERROR(IMPRODUCT(Data!A1:XFD1048576,1/0),\"error\")", "error")]
    [TestCase("ERROR.TYPE(IMPRODUCT(Data!A1:XFD1048576,Errors!A1:XFD1048576))", 2)]
    [TestCase("IMPRODUCT(TRANSPOSE(Few!A1:XFD1048576))", "0")]
    [TestCase("IMSUM(TRANSPOSE(Few!A1:XFD1048576))", "2+2i")]
    [TestCase("IMSUM(TAKE(TRANSPOSE(Few!A1:XFD1048576),2))", "2+2i")]
    [TestCase("IMPRODUCT(DROP(TRANSPOSE(Few!A1:XFD1048576),1))", "0")]
    [TestCase("IMSUM(CHOOSECOLS(TRANSPOSE(Few!A1:XFD1048576),1,2))", "2+2i")]
    [TestCase("SUM(TRANSPOSE(Few!A1:XFD1048576))", 2)]
    [TestCase("AVERAGEA(TRANSPOSE(Few!A1:XFD1048576))", 1)]
    [TestCase("TEXTJOIN(\",\",TRUE,TRANSPOSE(Few!A1:XFD1048576))", "2,2i")]
    [TestCase("MULTINOMIAL(TRANSPOSE(Few!A1:XFD1),3)", 10)]
    [TestCase("AREAS(Data!A1:XFD1048576)", 1)]
    [TestCase("CELL(\"address\",Data!A1:XFD1048576)", "Data!$A$1")]
    public void Full_sheet_can_be_argument(string formula, object expected)
    {
        using var cts = new CancellationTokenSource(TimeSpan.FromMinutes(1));
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var ws = wb.AddWorksheet();
        var data = wb.AddWorksheet("Data");
        data.Cell("B1").Value = 2;
        data.Cell("B2").Value = "2i";
        data.Cell("XFD1048576").Value = 2;
        data.Cell("C1").Value = 2;
        var few = wb.AddWorksheet("Few");
        few.Cell("B1").Value = 2;
        few.Cell("B2").Value = "2i";
        wb.AddWorksheet("Errors").Cell("XFD1048576").FormulaA1 = "1/0";
        ws.Cell("A1").FormulaA1 = formula;
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Cell("A1").Value);
    }

    [TestCase("IMSUM(TRANSPOSE(Data!B1:XFD1048576))")]
    [TestCase("IMPRODUCT(TRANSPOSE(Data!B1:XFD1048576))")]
    [CancelAfter(60_000)]
    public void Cancellation_stops_read_of_blank_items(string formula, CancellationToken testTimeout)
    {
        using var cts = CancellationTokenSource.CreateLinkedTokenSource(testTimeout);
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token });
        var ws = wb.AddWorksheet();
        wb.AddWorksheet("Data").Cell("XFD1048576").Value = 2;
        ws.Cell("A1").FormulaA1 = formula;
        cts.CancelAfter(TimeSpan.FromMilliseconds(200));

        Assert.Throws<OperationCanceledException>(() => _ = ws.Cell("A1").Value);
        Assert.IsFalse(testTimeout.IsCancellationRequested);
    }

    // Excel uses the decimal separator of the culture, but the sign is always the same.
    [TestCase("de-DE", "COMPLEX(1.5,-2.5)", "1,5-2,5i")]
    [TestCase("de-DE", "IMSUM(\"1,5-2,5i\",1)", "2,5-2,5i")]
    [TestCase("de-DE", "IFERROR(IMSUM(\"1.5-2.5i\",1),\"error\")", "error")]
    [TestCase("sv-SE", "COMPLEX(-1.5,-2.5)", "-1,5-2,5i")]
    [TestCase("sv-SE", "IMSUM(\"-1,5-2,5E-3i\",0)", "-1,5-0,0025i")]
    [TestCase("sv-SE", "COMPLEX(1.5E-20,-1.5E+21)", "1,5E-20-1,5E+21i")]
    [TestCase("sv-SE", "IMSUM(COMPLEX(1.5E-20,-1.5E+21),0)", "1,5E-20-1,5E+21i")]
    [TestCase("he-IL", "COMPLEX(-1.5E-20,1.5E+21)", "-1.5E-20+1.5E+21i")]
    [TestCase("he-IL", "IMSUM(COMPLEX(-1.5E-20,1.5E+21),0)", "-1.5E-20+1.5E+21i")]
    public void Decimal_separator_depends_on_culture(string culture, string formula, string expected)
    {
        var previous = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CultureInfo(culture);
        try
        {
            Assert.That(Evaluate(formula), Is.EqualTo((XLCellValue)expected));
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    [Test]
    public void Array_formula_calculates_each_item()
    {
        using var wb = new XLWorkbook();
        var ws = AddSheet(wb);
        ws.Range("D1:D3").FormulaArrayA1 = "IMPRODUCT(IMSUB(+A1:A3,1))";
        ws.Range("E1:E3").FormulaArrayA1 = "IMSUB(+A1:A3,1)";
        ws.Range("F1:G1").FormulaArrayA1 = "COMPLEX({1,2},3)";
        Assert.AreEqual("i", ws.Cell("E1").GetString());
        Assert.AreEqual("1", ws.Cell("E2").GetString());
        Assert.AreEqual("5i", ws.Cell("E3").GetString());
        Assert.AreEqual("-5", ws.Cell("D1").GetString());
        Assert.AreEqual("1+3i", ws.Cell("F1").GetString());
        Assert.AreEqual("2+3i", ws.Cell("G1").GetString());

        // A blank cell of an array is 0, but an omitted argument is not.
        ws.Range("H1:H2").FormulaArrayA1 = "IMSUB(+A3:A4,1)";
        ws.Range("I1:I2").FormulaArrayA1 = "IMSUB(+A3:A4,)";
        Assert.AreEqual("5i", ws.Cell("H1").GetString());
        Assert.AreEqual("-1", ws.Cell("H2").GetString());
        Assert.AreEqual(XLError.NoValueAvailable, ws.Cell("I2").Value);
    }

    // The recorded results of Excel in the repository DnaCalc/DnaCalc
    [TestCase(1e20, "100000000000000000000")]
    [TestCase(-1e20, "-100000000000000000000")]
    [TestCase(1e21, "1E+21")]
    [TestCase(9.999999999999993E+19, "99999999999999900000")]
    [TestCase(1e-19, "0.0000000000000000001")]
    [TestCase(1e-20, "1E-20")]
    [TestCase(1.2e-19, "1.2E-19")]
    [TestCase(1.00001E-14, "0.0000000000000100001")]
    [TestCase(-9.99999E-15, "-9.99999E-15")]
    [TestCase(-9.999990000000001E-14, "-0.0000000000000999999")]
    [TestCase(-1.2345678901234574E-06, "-1.23456789012346E-06")]
    [TestCase(12345678.901234567, "12345678.9012346")]
    [TestCase(122.99999999999997, "123")]
    [TestCase(1.7976931348623103E+308, "1.79769313486231E+308")]
    [TestCase(-1.797693134862308E+308, "-1.79769313486231E+308")]
    [TestCase(2.22507385850721E-308, "2.22507385850721E-308")]
    [TestCase(-2.2250738585072024E-308, "-0")]
    [TestCase(2.2250738585072014E-308, "0")]
    [TestCase(1.7976931348623157E+308, XLError.NumberInvalid)]
    [TestCase(-1.7976931348623157E+308, XLError.NumberInvalid)]
    [Issue("373")]
    public void Text_of_a_part_has_15_digits_and_the_limits_of_excel(double number, object expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;

        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate("COMPLEX(A1,0)"));
        Assert.AreEqual(XLCellValue.FromObject(expected), ws.Evaluate("IMCONJUGATE(A1)"));
        Assert.AreEqual(expected is string text ? text + "i" : XLError.NumberInvalid, ws.Evaluate("COMPLEX(0,A1)"));
    }

    [Test]
    [Issue("373")]
    public void Real_part_below_the_smallest_number_stays_in_the_text()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = -2.2250738585072014E-308;

        Assert.AreEqual("-0+i", ws.Evaluate("COMPLEX(A1,1)"));
    }

    [TestCase("IMREAL(\"0e999+0i\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1e999i\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"1e999\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"1e999+i\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1+1e999i\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"+4.9406564584124654e-324\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"-1.7976931348623157e308i\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"2.2250738585072014e-308\")", 0)]
    [TestCase("IMAGINARY(\"+2.2250738585072014e-308i\")", 0)]
    [TestCase("IMREAL(\"428931203794131e278\")", 4.28931203794131E+292)]
    [Issue("373")]
    public void Part_of_a_text_has_the_limits_of_a_number_in_a_text(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), Evaluate(formula));
    }

    [TestCase("IMCOS(\"134217728-0.1i\")")]
    [TestCase("IMSIN(\"-134217728+0.1i\")")]
    [TestCase("IMTAN(\"1e100+1e-100i\")")]
    [TestCase("IMCOT(\"134217728-0.1i\")")]
    [TestCase("IMCSC(\"134217728-0.1i\")")]
    [TestCase("IMSEC(\"-134217728+0.1i\")")]
    [Issue("373")]
    public void Real_part_of_a_trigonometric_function_has_the_limit_of_an_angle(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, Evaluate(formula));
        Assert.True(Evaluate(formula.Replace("134217728", "134217727").Replace("1e100", "1")).IsText);
    }

    private static XLCellValue Evaluate(string formula)
    {
        using var wb = new XLWorkbook();
        return AddSheet(wb).Evaluate(formula);
    }

    private static IXLWorksheet AddSheet(XLWorkbook wb)
    {
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = "1+i";
        ws.Cell("A2").Value = 2;
        ws.Cell("A3").Value = "1+5i";
        ws.Cell("B1").Value = 1;
        ws.Cell("B2").Value = true;
        return ws;
    }
}
