using System;
using System.Globalization;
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
    [TestCase("IMCOT(\"4+3i\")", "0.00490118239430447-0.999266927805902i")]
    [TestCase("IMSEC(\"4+3i\")", "-0.0652940278579471-0.0752249603027732i")]
    public void Example_of_documentation(string formula, string expected)
    {
        Assert.That(Evaluate(formula), Is.EqualTo((XLCellValue)expected));
    }

    // The value of an intermediate step is larger than the largest number.
    [Test]
    public void Large_result_is_not_an_error()
    {
        Assert.That((double)Evaluate("IMABS(IMSUB(IMDIV(IMCOS(\"709.5i\"),\"6.77493159657316E+307\"),1))"), Is.EqualTo(0).Within(1E-13));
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
    [TestCase("IMSUM(\"3 +i\")", "3+i")]
    [TestCase("IMSUM(\"3+-4i\")", "3-4i")] // The second number can have a sign of its own
    [TestCase("IMSUM(\"3--4i\")", "3+4i")]
    [TestCase("IMSUM(\"3 - + 4i\")", "3-4i")]
    [TestCase("IMSUM(\"3+-2i\")", "3-2i")]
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
    [TestCase("IMSQRT(-4)", "1.22514845490862E-16+2i")] // Excel for Mac has 1.22464679914735E-16
    [TestCase("IMSQRT(\"-4i\")", "1.4142135623731-1.41421356237309i")]
    [TestCase("IMSQRT(0)", "0")]
    [TestCase("IMPOWER(\"i\",2)", "-1+1.22514845490862E-16i")]
    [TestCase("IMPOWER(\"0\",2)", "0")]
    [TestCase("IMPOWER(\"4\",0.5)", "2")]
    [TestCase("IMPOWER(\"3+4i\",0)", "1")]
    [TestCase("IMEXP(0)", "1")]
    [TestCase("IMLN(-1)", "3.14159265358979i")]
    [TestCase("IMLOG10(1000)", "3")]
    [TestCase("IMLOG2(8)", "3")]
    [TestCase("IMTAN(\"1+800i\")", "i")]
    [TestCase("IMTAN(\"1+20.5i\")", "2.84224950638799E-18+i")]
    [TestCase("IMTAN(1)", "1.5574077246549")]
    [TestCase("IMCOT(\"1-800i\")", "i")]
    [TestCase("IMCOT(1)", "0.642092615934331")]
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
    [TestCase("IMABS(\"1,00\")", XLError.NumberInvalid)]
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
    [TestCase("IMPRODUCT(\"1E200\",\"1E200\")", XLError.IncompatibleValue)]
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
    [TestCase("IMSQRT(\"-1E300\")", XLError.NumberInvalid)] // The square of a part is too large
    [TestCase("IMPOWER(\"9E307+9E307i\",0.5)", XLError.NumberInvalid)]
    [TestCase("IMLN(\"9E307+9E307i\")", XLError.NumberInvalid)]
    [TestCase("IMLN(\"3E-308+3E-308i\")", XLError.NumberInvalid)] // The squares are zero
    [TestCase("IMCOT(\"1E-200+1E-200i\")", XLError.NumberInvalid)] // The denominator is zero
    [TestCase("IMSIN(\"1-710.5i\")", XLError.NumberInvalid)]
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
    [TestCase("MULTINOMIAL(TRANSPOSE(Few!A1:XFD1),3)", 9.999999999999998)]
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
        ws.Range("A1:A1").FormulaArrayA1 = formula;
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
        ws.Range("A1:A1").FormulaArrayA1 = formula;
        cts.CancelAfter(TimeSpan.FromMilliseconds(200));

        Assert.Throws<OperationCanceledException>(() => _ = ws.Cell("A1").Value);
        Assert.IsFalse(testTimeout.IsCancellationRequested);
    }

    // Excel uses the decimal separator of the culture, but the sign is always the same.
    [TestCase("de-DE", "COMPLEX(1.5,-2.5)", "1,5-2,5i")]
    [TestCase("de-DE", "IMSUM(\"1,5-2,5i\",1)", "2,5-2,5i")]
    [TestCase("de-DE", "IMSUM(\"1.5.2026-2,5i\",1)", "46144-2,5i")]
    [TestCase("de-DE", "IMSUM(\"1.5+2i\",\"1\")", "46144+2i")]
    [TestCase("tr-TR", "IMSUM(\"1.5+2i\",\"1\")", "46144+2i")]
    [TestCase("fr-FR", "IFERROR(IMSUM(\"1.5+2i\",\"1\"),\"error\")", "error")]
    // The letter e must start an exponent, also as the first letter of a month. This is not recorded in these cultures.
    [TestCase("tr-TR", "IFERROR(IMREAL(\"Eki 1\"),\"error\")", "error")]
    [TestCase("tr-TR", "IFERROR(IMREAL(\"+Eki 1\"),\"error\")", "error")]
    [TestCase("es-ES", "IFERROR(IMREAL(\"ene-1\"),\"error\")", "error")]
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
    [TestCase(1.7976931348623155E+308, "1.79769313486232E+308")]
    [TestCase(323530596709774.5, "323530596709775")]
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

    [TestCase("COMPLEX(0,1+2^-52)", "1i")]
    [TestCase("COMPLEX(3,-1-2^-52)", "3-1i")]
    [TestCase("COMPLEX(3,-1)", "3-i")]
    [Issue("390")]
    public void Only_a_factor_that_is_exactly_1_is_not_in_the_text(string formula, string expected)
    {
        Assert.AreEqual(expected, Evaluate(formula));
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

    // The recorded results of Excel in the repository DnaCalc/DnaCalc.
    [TestCase("IMABS(\"3%+4i\")", 4.000112498418013)]
    [TestCase("IMREAL(\"50%\")", 0.5)]
    [TestCase("IMREAL(\"1 1/2\")", 1.5)]
    [TestCase("IMREAL(\"(5)\")", -5)]
    [TestCase("IMREAL(\"+ 12%\")", 0.12)]
    [TestCase("IMREAL(\"2020-01-16i\")", 2020)]
    [TestCase("IMREAL(\"- 1 Jan\")", -46023)]
    [TestCase("IMAGINARY(\"2020-01-16i\")", -46038)] // The second hyphen is a part of the date
    [TestCase("IMAGINARY(\"1+2020-01-16i\")", 43846)]
    [TestCase("IMAGINARY(\"1+Feb 1i\")", 46054)]
    [TestCase("IMAGINARY(\"1+ 1 Jani\")", 46023)]
    [TestCase("IMAGINARY(\"1--12%i\")", 0.12)]
    [TestCase("IMAGINARY(\"1 +i\")", 1)]
    [TestCase("IMAGINARY(\"1+ 2i\")", 2)]
    [TestCase("IMREAL(\"Feb 1\")", XLError.NumberInvalid)] // The letter e must start an exponent
    [TestCase("IMREAL(\"1e\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1+1ei\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"- 1/2\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1+-1/2i\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1+ 12:34i\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"2/4\"&CHAR(10))", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"5-4\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"1,000\")", 1000)]
    [TestCase("IMREAL(\" 1/3\")", 46025)]
    [TestCase("IMREAL(\"0,524\")", XLError.NumberInvalid)]
    [TestCase("IMREAL(\"1,5+2i\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1+-i\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"1+ i\")", XLError.NumberInvalid)]
    [TestCase("IMAGINARY(\"+ i\")", XLError.NumberInvalid)]
    [Issue("339")]
    public void Part_of_a_text_can_be_a_percentage_a_fraction_or_a_date(string formula, object expected)
    {
        using var wb = new XLWorkbook(new LoadOptions { TimeProvider = new FixedClock() });
        Assert.AreEqual(XLCellValue.FromObject(expected), wb.AddWorksheet().Evaluate(formula));
    }

    [TestCase("IMSIN(134217727)", "-0.955993328772671")]
    [TestCase("IMCOS(134217727)", "-0.293388403557722")]
    [TestCase("IMSIN(\"134217727.5\")", XLError.NumberInvalid)]
    [TestCase("IMCOS(\"-134217727.5+i\")", XLError.NumberInvalid)]
    [TestCase("IMPRODUCT(1E300,1E300)", XLError.IncompatibleValue)]
    [TestCase("IMPRODUCT(1E300,1E300,\"x\")", XLError.IncompatibleValue)]
    [TestCase("IMPRODUCT(1E300,\"x\",1E300)", XLError.NumberInvalid)]
    [TestCase("IMPRODUCT(\"1e200+1e200i\",\"1e200-1e200i\")", XLError.IncompatibleValue)]
    [TestCase("IMPRODUCT(1E-300,1E-10,1E300)", "0")]
    [TestCase("IMPRODUCT(Z1,1E300,1E300)", "0")]
    [TestCase("IMPRODUCT(-(2^-1023))", "0")] // The factor 1 changes a very small number to zero
    [TestCase("IMSUM(9E307,9E307,#N/A)", XLError.NumberInvalid)]
    [TestCase("IMSUM(9E307,\"9E307\")", XLError.IncompatibleValue)]
    [TestCase("IMSUM(\"9E307\",9E307)", XLError.NumberInvalid)]
    [TestCase("IMSUB(9E307,-9E307)", "0")]
    [TestCase("IMSUB(\"9e307+5i\",\"-9e307+2i\")", "3i")]
    [Issue("390")]
    public void Limit_of_a_part_has_the_result_of_excel(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), Evaluate(formula));
    }

    // A number in a formula has only 15 digits, so the numbers are in cells.
    [TestCase("IMSUB(A1,A2)", "9007199254741000", 9.000000000000002, -9007199254740996d)]
    [TestCase("IMSUM(A1,A2)", "9007199254741000", 9.000000000000002, 9007199254740996d)]
    [TestCase("IMPRODUCT(A1:A7)", "7.1767166915624E+28", 345.9999999999982, -50.00000000000003, 394.0000000000001, 98.00000023841858, -4503599627370495.5, 70.99999999999994, 335.9999999999998)]
    [Issue("390")]
    public void Each_step_has_two_roundings(string formula, string expected, params double[] numbers)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(numbers);
        Assert.AreEqual(expected, ws.Evaluate(formula).GetText());
    }

    // The recorded results of Excel in the repository DnaCalc/DnaCalc. The formula of Excel can have a large rounding error.
    [TestCase("IMARGUMENT(\"1e-300+1e9i\")", XLError.DivisionByZero)] // The quotient of the parts is too large
    [TestCase("IMARGUMENT(\"-1e-300-1e108i\")", XLError.DivisionByZero)]
    [TestCase("IMARGUMENT(\"-1+1e9i\")", 1.5707963277948964)]
    [TestCase("IMSQRT(1.0000000000000002E+308)", XLError.NumberInvalid)]
    [TestCase("IMSQRT(\"-3.895248573609556E+275\")", XLError.NumberInvalid)]
    [TestCase("IMSQRT(\"2.4347494276195993E-169\")", "0")]
    [TestCase("IMSQRT(\"1.3e154+1.3e154i\")", "0")] // Only the sum of the squares is too large
    [TestCase("IMSQRT(\"1e-300-1e9i\")", "31622.7766016838")]
    [TestCase("IMSQRT(\"-1e-300+1e108i\")", "1E+54")]
    [TestCase("IMSQRT(\"-1\")", "6.1257422745431E-17+i")]
    [TestCase("IMLN(\"1E+200+1E+200i\")", XLError.NumberInvalid)]
    [TestCase("IMLN(\"1e-160+1e-160i\")", XLError.NumberInvalid)]
    [TestCase("IMLN(\"1E+300i\")", "690.775527898214+1.5707963267949i")]
    [TestCase("IMPOWER(\"1e-160+1e-160i\",-1)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"1E+300i\",-1)", "-1E-300i")]
    [TestCase("IMPOWER(-1E155,1)", XLError.NumberInvalid)] // The square of a negative real number is too large
    [TestCase("IMPOWER(\"-1E+155\",0.5)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"1E+155+1i\",-0.025)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"1E+155\",1)", "1E+155")] // A positive real number has no square
    [TestCase("IMPOWER(\"1E-160\",1)", "1E-160")]
    [TestCase("IMPOWER(\"-1E-154\",1)", "0")]
    [TestCase("IMPOWER(\"-i\",3)", "-1.83772268236293E-16+i")]
    [TestCase("IMPOWER(\"1E-160i\",1)", "6.1257422745431E-177+1E-160i")]
    [TestCase("IMPOWER(-1.3E154,1)", "-1.3E+154+1.59269299138121E+138i")]
    [TestCase("IMEXP(\"1e-5+2e5i\")", "0.997454021377453-0.0714526097350478i")]
    [TestCase("IMPOWER(\"-1E-154\",-1)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"-1E-160\",0)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"-2.2250738585072014E-308\",1)", "0")]
    [TestCase("IMPOWER(\"1E-155-1E-200i\",1)", "0")]
    [TestCase("IMPOWER(\"-1E-151+1E-154i\",1)", "-9.99999500000375E-152+9.99999500000604E-155i")] // One square is zero
    [TestCase("IMPOWER(\"-1E-151+1E-154i\",-1)", "-9.99999500000375E+150-9.99999500000604E+147i")]
    [TestCase("IMPOWER(-0.49,-1E+308)", "0")] // The angle is too large
    [TestCase("IMPOWER(-0.49,1E+308)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(\"-1e-200+1e-200i\",-(2^1023))", "0")] // The distance from zero is also zero
    [TestCase("IMPOWER(\"1e-300-1e9i\",1)", XLError.NumberInvalid)]
    [TestCase("IMPOWER(-1.00000001,-200000000)", "2.43291317108585E+307+2.43291317108585E+307i")]
    [TestCase("IMPOWER(-1,100000000)", XLError.NumberInvalid)]
    [TestCase("IMTAN(134217728)", XLError.NumberInvalid)]
    [TestCase("IMEXP(\"1e3+1i\")", "9.71297746009434E+307+1.51270661257499E+308i")]
    [TestCase("IMEXP(\"709.7001-0.785j\")", "1.27166703516401E+308-1.27065477562093E+308j")]
    [TestCase("IMEXP(709.7001)", XLError.NumberInvalid)]
    [TestCase("IMEXP(\"-1+134217727.5i\")", "6.61334345850887E+307+6.61334345850887E+307i")]
    [TestCase("IMEXP(\"-709+1e9i\")", "0")]
    [TestCase("IMSIN(\"0.1+0.1i\")", "0.100332999841314+0.0996663334921077i")]
    [TestCase("IMSIN(\"10+0.1i\")", "-0.546743483954165-0.0840470681017694i")]
    [TestCase("IMSIN(\"0+1e-16i\")", "0")] // The difference of the exponential functions is zero
    [TestCase("IMSIN(\"0.5+709.70000000001i\")", XLError.NumberInvalid)]
    [TestCase("IMCOS(\"0.1-0.1i\")", "0.999983333337301+0.00999998888888978i")]
    [TestCase("IMCOS(\"1-0.1i\")", "0.543006069407642+0.0842874137842046i")]
    [TestCase("IMCOS(\"6.339-0.095i\")", "1.00295162684927+0.00530761831672618i")]
    [TestCase("IMCOS(\"0.5-708.396418532265i\")", XLError.NumberInvalid)]
    [TestCase("IMTAN(\"15.913+4.53i\")", "0.0000926510340254846+0.999786844210205i")]
    [TestCase("IMTAN(\"-67.812-9.051i\")", "1.40360177873856E-08-1.00000002365552i")]
    [TestCase("IMTAN(\"1.5707963267948966+1e-100i\")", XLError.NumberInvalid)]
    [TestCase("IMTAN(\"1E+300+1E+300i\")", "i")] // The angle is also too large
    [TestCase("IMCOT(\"0.1-0.1i\")", "4.96671119559759+5.03337769295277i")]
    [TestCase("IMCOT(\"13.869+1.293i\")", "0.0678105244199331-0.875933237962406i")]
    [TestCase("IMCOT(\"0+1e-8i\")", XLError.NumberInvalid)]
    [TestCase("IMCSC(\"1+i\")", "0.621518017170428-0.303931001628427i")]
    [TestCase("IMCSC(\"0+1e-9i\")", XLError.NumberInvalid)]
    [TestCase("IMSEC(\"1e10+1e10i\")", "0")]
    [TestCase("IMCSCH(\"7.45E-155+7.45E-155i\")", XLError.NumberInvalid)]
    [TestCase("IMCSCH(\"7.47E-155+7.47E-155i\")", "6.69344042838019E+153-6.69344042838019E+153i")]
    [TestCase("IMCSCH(\"1e10+1e10i\")", "0")]
    [TestCase("IMSINH(\"709.5+3e-308i\")", XLError.NumberInvalid)] // The logarithm of the product does not exist
    [TestCase("IMCOSH(\"-708.5+4.4e-308i\")", XLError.NumberInvalid)]
    [Issue("390")]
    public void Result_has_the_formula_of_excel(string formula, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), Evaluate(formula));
    }

    // The recorded results of Excel in the repository DnaCalc/DnaCalc
    [TestCase("IMLOG10", -0.00037476362825309925, "-3.4262425651041+1.36437635384184i")]
    [TestCase("IMLOG10", 68.57382844867897, "1.8361583966248")]
    [TestCase("IMLOG2", 3.5419708043183036, "1.82455232032281")]
    [TestCase("IMLOG2", -498.9892525466886, "8.96286493226197+4.53236014182719i")]
    [TestCase("IMCOT", 2.9961968957954457, "-6.82924606511854")]
    [TestCase("IMCOT", 134217728, "0")]
    [TestCase("IMCSC", -0.7931700497768759, "-1.40334938271181")]
    [TestCase("IMCSCH", 0.0010524231383612886, "950.187979483262")]
    [TestCase("IMCSCH", 26.031907516471293, "9.89728799800911E-12")]
    [TestCase("IMSECH", 0.1, "0.995020748953227")]
    [TestCase("IMSECH", 2.6198415434961357E-05, "0.999999999656822")]
    [TestCase("IMSINH", 0.011367372255030673, "0.0113676170665237")]
    [TestCase("IMSINH", 14.760729917301838, "1286688.90556542")]
    [TestCase("IMCOSH", -7.481373018549199, "887.338165067785")]
    [Issue("390")]
    public void Result_for_a_real_number_has_the_formula_of_excel(string function, double number, string expected)
    {
        Assert.AreEqual(expected, EvaluateWithCell(function, number));
    }

    // The exact value is nearer to the other number, but it is nearly in the middle.
    [TestCase("IMCOSH", 5.411847985010633E-05, "1.00000000146441")]
    [TestCase("IMCSCH", 0.017993021697958633, "55.5741031542862")]
    [TestCase("IMSECH", 0.0010217807931792772, "0.999999477982232")]
    [TestCase("IMCOT", 0.9013830821444909, "0.791299576242456")]
    [Issue("390")]
    public void Step_of_a_function_has_two_roundings(string function, double number, string expected)
    {
        Assert.AreEqual(expected, EvaluateWithCell(function, number));
    }

    // The results of Excel for a number with less than the 53 bits of a double. It is 2^-1023 or its negative.
    [TestCase("IMCSCH", 1, "8.98846567431158E+307")]
    [TestCase("IMCSC", 1, XLError.NumberInvalid)]
    [TestCase("IMCOT", 1, XLError.NumberInvalid)]
    [TestCase("IMSINH", -1, "0")]
    [TestCase("IMSIN", -1, "0")]
    [TestCase("IMTAN", -1, "-0")]
    [Issue("390")]
    public void Function_of_a_subnormal_number_has_the_result_of_excel(string function, int sign, object expected)
    {
        Assert.AreEqual(XLCellValue.FromObject(expected), EvaluateWithCell(function, Math.ScaleB(sign, -1023)));
    }

    // Both hyperbolic functions of 709.5 and of 400 are half of the exponential function.
    [TestCase("IMSINH(\"709.5+i\")", "IMSINH(\"400+i\")")]
    [TestCase("IMCOSH(\"709.5+i\")", "IMCOSH(\"400+i\")")]
    [TestCase("IMSINH(\"-709.5+i\")", "IMSINH(\"-400+i\")")]
    [TestCase("IMCOSH(\"-709.5+i\")", "IMCOSH(\"-400+i\")")]
    [Issue("390")]
    public void Large_hyperbolic_function_has_the_signs_of_a_smaller_one(string large, string smaller)
    {
        Assert.That((double)Evaluate($"IMREAL({large})/IMREAL({smaller})/EXP(309.5)"), Is.EqualTo(1).Within(1E-12));
        Assert.That((double)Evaluate($"IMAGINARY({large})/IMAGINARY({smaller})/EXP(309.5)"), Is.EqualTo(1).Within(1E-12));
    }

    // Excel has the opposite signs for the hyperbolic cosecant of a large number.
    [TestCase("IMCSCH(\"355+i\")", "IMCSCH(\"300+i\")", -1)]
    [TestCase("IMCSCH(\"-355+i\")", "IMCSCH(\"-300+i\")", -1)]
    [TestCase("IMSECH(\"355+i\")", "IMSECH(\"300+i\")", 1)]
    [TestCase("IMSEC(\"1+355i\")", "IMSEC(\"1+300i\")", 1)]
    [TestCase("IMCSC(\"1-355i\")", "IMCSC(\"1-300i\")", 1)]
    [Issue("390")]
    public void Large_reciprocal_function_has_the_limits_of_excel(string large, string smaller, double sign)
    {
        Assert.That((double)Evaluate($"IMREAL({large})/IMREAL({smaller})*EXP(55)"), Is.EqualTo(sign).Within(1E-12));
        Assert.That((double)Evaluate($"IMAGINARY({large})/IMAGINARY({smaller})*EXP(55)"), Is.EqualTo(sign).Within(1E-12));
    }

    // A constant of a formula has only 15 digits, but the number of a cell has all of them.
    private static XLCellValue EvaluateWithCell(string function, double number)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;
        return ws.Evaluate($"{function}(A1)");
    }

    private static XLCellValue Evaluate(string formula)
    {
        using var wb = new XLWorkbook(new LoadOptions { TimeProvider = new FixedClock() });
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

    private sealed class FixedClock : TimeProvider
    {
        public override DateTimeOffset GetUtcNow() => new(2026, 6, 1, 12, 0, 0, TimeSpan.Zero);
    }
}
