using System;
using System.Collections.Generic;
using System.Threading;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[SetCulture("en-US")]
[Issue("20")]
public class BesselAndErrorFunctionTests
{
    // The documentation of Excel shows only some digits of the results.
    [TestCase("BESSELI(1.5,1)", 0.981666428)]
    [TestCase("BESSELK(1.5,1)", 0.277387804)]
    [TestCase("BESSELY(2.5,1)", 0.145918138)]
    [TestCase("ERF(0.745)", 0.70792892)]
    [TestCase("ERF(1)", 0.84270079)]
    [TestCase("ERF.PRECISE(0.745)", 0.70792892)]
    [TestCase("ERF.PRECISE(1)", 0.84270079)]
    [TestCase("ERFC(1)", 0.15729921)]
    [TestCase("ERFC.PRECISE(1)", 0.15729921)]
    public void Example_of_documentation(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1E-8));
    }

    // The values are from mpmath 1.4.1.
    [TestCase("BESSELJ(0,0)", 1)]
    [TestCase("BESSELJ(0,3)", 0)]
    [TestCase("BESSELJ(1.9,2)", 0.32992572769238722)] // The documentation has 0.329925829, with six correct digits
    [TestCase("BESSELJ(0.1,0)", 0.99750156206604)]
    [TestCase("BESSELJ(10,3)", 0.05837937930518681)]
    [TestCase("BESSELJ(10,3.9)", 0.05837937930518681)] // The order is truncated
    [TestCase("BESSELJ(24.9,20)", 0.06422099357756961)]
    [TestCase("BESSELJ(10,60)", 6.909433249439962e-41)]
    [TestCase("BESSELJ(30,4)", -0.05260900032132035)]
    [TestCase("BESSELJ(1000,0)", 0.02478668615242017)]
    [TestCase("BESSELJ(1000,1)", 0.004728311907089524)]
    [TestCase("BESSELJ(200,150)", -0.03159355927345842)]
    [TestCase("BESSELJ(200,230)", 7.046643836201943e-7)]
    [TestCase("BESSELJ(2000,1990)", 0.0535920158047281)]
    [TestCase("BESSELJ(-2.5,3)", -0.2166003910391135)]
    [TestCase("BESSELJ(-2.5,0.9)", -0.04838377646819794)] // The order is truncated to 0
    [TestCase("BESSELJ(1E8,2)", -3.20602938791338417e-5)]
    [TestCase("BESSELJ(0.00001,5)", 2.604166666655817e-29)]
    [TestCase("BESSELJ(1E-300,1)", 5e-301)]
    [TestCase("BESSELJ(-1E-300,1)", -5e-301)]
    [TestCase("BESSELJ(50,1000)", 0)] // The result is smaller than the smallest number
    [TestCase("BESSELI(0,0)", 1)]
    [TestCase("BESSELI(0,2)", 0)]
    [TestCase("BESSELI(0.1,0)", 1.002501562934096)]
    [TestCase("BESSELI(700,0)", 1.529593347671874e+302)]
    [TestCase("BESSELI(300,250)", 3.556046115055269e+85)]
    [TestCase("BESSELI(0.5,100)", 6.672152410844657e-219)]
    [TestCase("BESSELI(1000,900)", 1.452670503001565e+266)]
    [TestCase("BESSELI(-3,1)", -3.953370217402609)]
    [TestCase("BESSELI(-3,2)", 2.245212440929951)]
    [TestCase("BESSELI(1,10000000)", 0)]
    [TestCase("BESSELJ(1,10000000.9)", 0)]
    [TestCase("BESSELK(3E-308,0)", 708.2135278691563)]
    [TestCase("BESSELK(1E-10,0)", 23.14178244559887)]
    [TestCase("BESSELK(1E-10,1)", 10000000000)]
    [TestCase("BESSELK(0.01,3)", 7999900.001249882)]
    [TestCase("BESSELK(20,2)", 6.329543612292228e-10)]
    [TestCase("BESSELK(26,0)", 1.249877397985072e-12)]
    [TestCase("BESSELK(700,0)", 4.669776431685377e-306)]
    [TestCase("BESSELK(710,300)", 2.76680799062e-283)]
    [TestCase("BESSELK(2,100)", 4.619415977601275e+155)]
    [TestCase("BESSELK(1000,1)", 0)]
    [TestCase("BESSELY(3E-308,0)", -450.86273489970404)]
    [TestCase("BESSELY(1E-9,0)", -13.26664507493839)]
    [TestCase("BESSELY(1E-9,1)", -636619772.3675813)]
    [TestCase("BESSELY(0.5,2)", -5.441370837174266)]
    [TestCase("BESSELY(10,0)", 0.05567116728359939)]
    [TestCase("BESSELY(24.9,5)", -0.1401863827661421)]
    [TestCase("BESSELY(30,3)", -0.06803569025319872)]
    [TestCase("BESSELY(30,60)", -62466251044.72868)]
    [TestCase("BESSELY(1000,1)", -0.02478433129235178)]
    [TestCase("BESSELY(1E8,1)", -3.20602949750925202e-5)]
    [TestCase("BESSELY(5,100)", -5.084863916020223e+115)]
    [TestCase("ERF(0)", 0)]
    [TestCase("ERF(1E-300)", 1.1283791670955126e-300)]
    [TestCase("ERF(0.1)", 0.1124629160182849)]
    [TestCase("ERF(-0.6)", -0.60385609084792591)]
    [TestCase("ERF(2.5)", 0.99959304798255504)]
    [TestCase("ERF(-1E308)", -1)]
    [TestCase("ERF(5,6)", 1.5374368445009168e-12)] // Excel subtracts two numbers near 1. The result has only few digits.
    [TestCase("ERF(-6,-5)", 1.5374368445009168e-12)]
    [TestCase("ERF(-1,2)", 1.8380230579686676)]
    [TestCase("ERF(2,-1)", -1.8380230579686676)]
    [TestCase("ERFC(0)", 1)]
    [TestCase("ERFC(0.4999)", 0.47958800483861341)]
    [TestCase("ERFC(0.5)", 0.47950012218695346)]
    [TestCase("ERFC(3)", 2.2090496998585441e-5)]
    [TestCase("ERFC(10)", 2.0884875837625448e-45)]
    [TestCase("ERFC(26.5)", 2.2109076642637343e-307)]
    [TestCase("ERFC(1E308)", 0)]
    [TestCase("ERFC(-2)", 1.9953222650189527)]
    [TestCase("ERFC.PRECISE(10)", 2.0884875837625448e-45)]
    [TestCase("ERF.PRECISE(0.1)", 0.1124629160182849)]
    public void Result_has_precision_of_double(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1E-12).Percent);
    }

    // J(n+1)*Y(n) - J(n)*Y(n+1) = 2/(pi*x), and I(n)*K(n+1) + I(n+1)*K(n) = 1/x
    [TestCase("PI()*999000/2*(BESSELJ(999000,1E6)*BESSELY(999000,999999)-BESSELJ(999000,999999)*BESSELY(999000,1E6))")]
    [TestCase("PI()*3000000/2*(BESSELJ(3000000,1E6)*BESSELY(3000000,999999)-BESSELJ(3000000,999999)*BESSELY(3000000,1E6))")]
    [TestCase("662700*(BESSELI(662700,1E6)*BESSELK(662700,999999)+BESSELI(662700,999999)*BESSELK(662700,1E6))")]
    public void Largest_order_satisfies_wronskian(string formula)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(1).Within(1E-10));
    }

    [TestCase("BESSELJ(1,-1)", XLError.NumberInvalid)]
    [TestCase("BESSELI(1,-1)", XLError.NumberInvalid)]
    [TestCase("BESSELK(1,-1)", XLError.NumberInvalid)]
    [TestCase("BESSELY(1,-1)", XLError.NumberInvalid)]
    [TestCase("BESSELJ(1,-0.5)", XLError.NumberInvalid)]
    [TestCase("BESSELJ(1,10000001)", XLError.NumberInvalid)]
    [TestCase("BESSELJ(,1)", XLError.NoValueAvailable)] // An omitted argument is not a blank cell
    [TestCase("BESSELJ(1,)", XLError.NoValueAvailable)]
    [TestCase("BESSELI(,1)", XLError.NoValueAvailable)]
    [TestCase("BESSELK(,1)", XLError.NoValueAvailable)]
    [TestCase("BESSELY(,1)", XLError.NoValueAvailable)]
    [TestCase("ERF(,1)", XLError.NoValueAvailable)]
    [TestCase("ERF(1,)", XLError.NoValueAvailable)]
    [TestCase("BESSELK(0,1)", XLError.NumberInvalid)]
    [TestCase("BESSELK(-1,1)", XLError.NumberInvalid)]
    [TestCase("BESSELY(0,1)", XLError.NumberInvalid)]
    [TestCase("BESSELY(-1,1)", XLError.NumberInvalid)]
    [TestCase("BESSELI(720,0)", XLError.NumberInvalid)] // The result is larger than the largest number
    [TestCase("BESSELK(0.001,1000)", XLError.NumberInvalid)]
    [TestCase("BESSELY(0.001,1000)", XLError.NumberInvalid)]
    [TestCase("BESSELJ(\"text\",1)", XLError.IncompatibleValue)]
    [TestCase("BESSELJ(1,\"text\")", XLError.IncompatibleValue)]
    [TestCase("BESSELJ(TRUE,1)", XLError.IncompatibleValue)]
    [TestCase("BESSELJ(1,TRUE)", XLError.IncompatibleValue)]
    [TestCase("BESSELJ(#DIV/0!,1)", XLError.DivisionByZero)]
    [TestCase("BESSELJ(1,#N/A)", XLError.NoValueAvailable)]
    [TestCase("ERF(\"text\")", XLError.IncompatibleValue)]
    [TestCase("ERF(TRUE)", XLError.IncompatibleValue)]
    [TestCase("ERF(1,TRUE)", XLError.IncompatibleValue)]
    [TestCase("ERF(1,#N/A)", XLError.NoValueAvailable)]
    [TestCase("ERF.PRECISE(\"text\")", XLError.IncompatibleValue)]
    [TestCase("ERFC(\"text\")", XLError.IncompatibleValue)]
    [TestCase("ERFC(TRUE)", XLError.IncompatibleValue)]
    [TestCase("ERFC.PRECISE(#DIV/0!)", XLError.DivisionByZero)]
    public void Invalid_argument_is_error(string formula, XLError expected)
    {
        Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)expected));
    }

    [TestCase("BESSELK(1E300,1000000)")]
    [TestCase("BESSELJ(1E-300,1000000)")]
    public void Extreme_argument_has_result_near_zero(string formula)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(0).Within(1E-100));
    }

    // The limit is different for the order 1. The results are from Excel 365.
    [TestCase("BESSELJ(134217727.7,0)", false)]
    [TestCase("BESSELJ(134217727.8,0)", true)]
    [TestCase("BESSELJ(-134217729,1)", false)]
    [TestCase("BESSELJ(134217729.3,1)", false)]
    [TestCase("BESSELJ(134217729.4,1)", true)]
    [TestCase("BESSELJ(-134217730,1)", true)]
    [TestCase("BESSELJ(134217727.7,2)", false)]
    [TestCase("BESSELJ(134217727.9,2)", true)]
    [TestCase("BESSELJ(-1E300,3)", true)]
    [TestCase("BESSELY(134217727,0)", false)]
    [TestCase("BESSELY(134217728,0)", true)]
    [TestCase("BESSELY(1E10,0)", true)]
    // The other numbers have no recorded result.
    [TestCase("BESSELJ(1.7E308,3)", true)]
    [TestCase("BESSELJ(1E300,1000000)", true)]
    [TestCase("BESSELY(1E300,1000000)", true)]
    [Issue("339")]
    public void Large_argument_has_no_result(string formula, bool isError)
    {
        var result = XLWorkbook.EvaluateExpr(formula);
        Assert.AreEqual(isError, result.IsError && result.GetError() == XLError.NumberInvalid);
        Assert.AreEqual(!isError, result.IsNumber);
    }

    [TestCase("BESSELI(1E300,0)")]
    [TestCase("BESSELI(3E307,0)")]
    [TestCase("BESSELI(3E307,1)")]
    [TestCase("BESSELI(-3E307,1)")]
    [TestCase("BESSELI(1.7E308,0)")]
    [TestCase("BESSELI(-1.7E308,1)")]
    [TestCase("BESSELI(1.7E308,10000000)")]
    public void Function_without_limit_is_an_error_for_a_large_number(string formula)
    {
        Assert.That(XLWorkbook.EvaluateExpr(formula), Is.EqualTo((XLCellValue)XLError.NumberInvalid));
    }

    [TestCase("BESSELI(NOW()*0+10,50)")]
    [TestCase("BESSELJ(NOW()*0+10,2)")]
    [TestCase("BESSELJ(NOW()*0+100,20)")]
    [TestCase("BESSELJ(NOW()*0+100,200)")]
    [TestCase("BESSELK(NOW()*0+100,50)")]
    [TestCase("BESSELY(NOW()*0+1000,900)")]
    public void Cancellation_stops_calculation(string formula)
    {
        using var cts = new CancellationTokenSource();
        using var wb = new XLWorkbook(new LoadOptions { CancellationToken = cts.Token, TimeProvider = new CancelTimeProvider(cts) });
        var ws = wb.AddWorksheet();
        ws.Cell("A1").FormulaA1 = formula;

        // The function gets its argument from the clock, so the cancellation is just before the function.
        var ex = Assert.Throws<OperationCanceledException>(() => _ = ws.Cell("A1").Value);
        StringAssert.Contains("BesselFunctions", ex?.StackTrace);
    }

    private sealed class CancelTimeProvider(CancellationTokenSource cts) : TimeProvider
    {
        public override DateTimeOffset GetUtcNow()
        {
            cts.Cancel();
            return DateTimeOffset.UnixEpoch;
        }
    }
}
