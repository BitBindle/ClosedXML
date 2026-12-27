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

    // The approximations of Excel have a relative error of up to 1E-5 where the function is near zero. The values are from mpmath 1.4.1.
    [TestCase("BESSELJ(0,0)", 1)]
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
    [TestCase("BESSELJ(50,1000)", 0)] // The result is smaller than the smallest number
    [TestCase("BESSELI(0.1,0)", 1.002501562934096)]
    [TestCase("BESSELI(700,0)", 1.529593347671874e+302)]
    [TestCase("BESSELI(300,250)", 3.556046115055269e+85)]
    [TestCase("BESSELI(0.5,100)", 6.672152410844657e-219)]
    [TestCase("BESSELI(-3,1)", -3.953370217402609)]
    [TestCase("BESSELI(-3,2)", 2.245212440929951)]
    [TestCase("BESSELI(1,10000000)", 0)]
    [TestCase("BESSELJ(1,10000000.9)", 0)]
    [TestCase("BESSELK(1E-10,0)", 23.14178244559887)]
    [TestCase("BESSELK(1E-10,1)", 10000000000)]
    [TestCase("BESSELK(0.01,3)", 7999900.001249882)]
    [TestCase("BESSELK(20,2)", 6.329543612292228e-10)]
    [TestCase("BESSELK(26,0)", 1.249877397985072e-12)]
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
    public void Bessel_function_is_near_the_exact_value(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1E-3).Percent);
    }

    // The results are from Excel 365, build 20527, in the repository DnaCalc/dnacalc.
    [TestCase("BESSELJ", 0, 0, 1.00000000283141)]
    [TestCase("BESSELJ", 0, 1, 0)]
    [TestCase("BESSELJ", 0, 2, 0)]
    [TestCase("BESSELJ", 0.3, 0, 0.9776262482903991)]
    [TestCase("BESSELJ", 0.3, 10, 1.5858465157002566e-15)]
    [TestCase("BESSELJ", 1.5, 2.9, 0.23208767901744795)]
    [TestCase("BESSELJ", 7.7, 1, 0.18131271111926633)]
    [TestCase("BESSELJ", 8, 0, 0.17165080731769355)]
    [TestCase("BESSELJ", 8, 1, 0.2346283865070744)]
    [TestCase("BESSELJ", 12.3, 5, -0.008404740682297629)]
    [TestCase("BESSELJ", 12.3, 10, 0.29033292984465187)]
    [TestCase("BESSELJ", 25.6, 3, 0.02320397550355268)]
    [TestCase("BESSELJ", -1.7, 3, -0.08514992699604076)]
    [TestCase("BESSELJ", -9.1, 2, 0.1653220550962456)]
    [TestCase("BESSELJ", -9.1, 1, -0.23242684258301227)]
    [TestCase("BESSELJ", 1E-300, 1, 5.000000000760061e-301)]
    [TestCase("BESSELJ", 100, 50, -0.03869833967236762)]
    [TestCase("BESSELJ", 5, 10000000, 0)]
    [TestCase("BESSELJ", 134217727.5, 0, -3.792512787637833e-05)]
    [TestCase("BESSELY", 0.3, 0, -0.8072735831518252)]
    [TestCase("BESSELY", 0.3, 1, -2.2931051371003743)]
    [TestCase("BESSELY", 7.7, 3, 0.10792047761717667)]
    [TestCase("BESSELY", 8, 0, 0.22352148924968093)]
    [TestCase("BESSELY", 8, 1, -0.1580604618351462)]
    [TestCase("BESSELY", 12.3, 10, 0.029959461255184783)]
    [TestCase("BESSELY", 1E-300, 1, -6.366197719999999e+299)]
    [TestCase("BESSELY", 100, 50, 0.07650526395183914)]
    [TestCase("BESSELI", 0, 0, 1)]
    [TestCase("BESSELI", 0, 2, 0)]
    [TestCase("BESSELI", 0.3, 0, 1.022626867389383)]
    [TestCase("BESSELI", 0.3, 10, 1.5923473392286968e-15)]
    [TestCase("BESSELI", 3.75, 0, 9.118945993790991)]
    [TestCase("BESSELI", 3.75, 1, 7.78001515135595)]
    [TestCase("BESSELI", -1.7, 3, -0.12223265073645169)]
    [TestCase("BESSELI", -9.1, 1, -1133.6463182427724)]
    [TestCase("BESSELI", -9.1, 2, 952.5816451277452)]
    [TestCase("BESSELI", 1E-300, 1, 5e-301)]
    [TestCase("BESSELI", 100, 50, 4.821955805639919e+36)]
    [TestCase("BESSELI", 709.7, 0, 2.4788083687166675e+306)]
    [TestCase("BESSELK", 0.3, 0, 1.3724600403914842)]
    [TestCase("BESSELK", 0.3, 1, 3.0559920405188867)]
    [TestCase("BESSELK", 2, 0, 0.11389388)]
    [TestCase("BESSELK", 2.5, 0, 0.06234755419101918)]
    [TestCase("BESSELK", 2.5, 1, 0.07389081565026694)]
    [TestCase("BESSELK", 25.6, 10, 1.250150758196594e-11)]
    [TestCase("BESSELK", 1E-300, 1, 9.999999999999999e+299)]
    [TestCase("BESSELK", 100, 50, 9.274522583274689e-40)]
    [TestCase("BESSELK", 700, 2, 4.669776528722504e-306)]
    [TestCase("BESSELK", 706, 0, 0)]
    [TestCase("BESSELK", 710, 300, 0)] // Not recorded
    [TestCase("BESSELK", 1E300, 10000000, 0)] // Not recorded
    [TestCase("BESSELJ", 13, 5, 0.13161964888736394)]
    [TestCase("BESSELJ", 49.99999999999997, 16, 0.004898160809126764)]
    [TestCase("BESSELJ", 127, 3, -0.039121829925160924)]
    [TestCase("BESSELJ", 200, 7, 0.05576266018828878)]
    [TestCase("BESSELJ", 2574.8055419921875, 0, -0.007745857723442349)]
    [TestCase("BESSELJ", 32866.421875, 2, 0.0005923997635692153)]
    [TestCase("BESSELJ", 217989.28125, 10, -0.0016139432209676954)]
    [TestCase("BESSELI", 9.596679432055105, 18.084382450536253, 0.0009220209715497286)]
    [TestCase("BESSELI", 19.448855628686605, 3.084232923983487, 20084835.36778911)]
    [TestCase("BESSELI", 30.323586651396862, 1.5776903356413006, 1056632961581.4291)]
    [TestCase("BESSELI", 39.51040079061519, 9.282055101298107, 3267202981620125)]
    [TestCase("BESSELK", 0.16786624606935518, 15.594293733947659, 6.027803430042487e+26)]
    [TestCase("BESSELK", 8.823383357373629, 17.360770270903007, 35.670005455516545)]
    [TestCase("BESSELK", 17.87219560848955, 11.998266995887816, 1.265185734609632e-07)]
    [TestCase("BESSELK", 27.488603934645372, 9.830903154283433, 1.1535637828959512e-12)]
    [TestCase("BESSELK", 38.40076502764869, 2.6692579963538066, 4.4625358764713565e-18)]
    [Issue("339")]
    public void Bessel_function_has_the_approximation_of_excel(string function, double x, double order, double expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = x;
        ws.Cell("B1").Value = order;
        Assert.AreEqual(expected, ws.Evaluate($"{function}(A1,B1)").GetNumber());
    }

    // A subnormal number is 0 in the products of Excel. The results are from Excel 365.
    [TestCase("BESSELJ(A1,0)", 1.00000000283141)]
    [TestCase("BESSELJ(A1,1)", 0)]
    [TestCase("BESSELJ(A1,2)", null)]
    [TestCase("BESSELI(A1,0)", 1)]
    [TestCase("BESSELI(A1,1)", 0)]
    [TestCase("BESSELI(A1,2)", null)]
    [TestCase("BESSELY(A1,1)", 0)]
    [TestCase("BESSELY(A1,2)", null)]
    [TestCase("BESSELK(A1,0)", null)]
    [TestCase("BESSELK(A1,1)", null)]
    [Issue("339")]
    public void Bessel_function_of_subnormal_number(string formula, double? expected)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = double.Epsilon;
        Assert.AreEqual(expected ?? (XLCellValue)XLError.NumberInvalid, ws.Evaluate(formula));
    }

    // The values are from mpmath 1.4.1.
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
    [TestCase("300*(BESSELI(300,150)*BESSELK(300,151)+BESSELI(300,151)*BESSELK(300,150))")]
    public void Large_order_satisfies_wronskian(string formula)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(1).Within(1E-6));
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
    [TestCase("BESSELI(709.7000001,0)", XLError.NumberInvalid)] // The limit of Excel. A smaller number has a result
    [TestCase("BESSELI(1000,900)", XLError.NumberInvalid)]
    [TestCase("BESSELI(1E-200,3)", XLError.NumberInvalid)] // The steps of the calculation are too large
    [TestCase("BESSELJ(1E-200,3)", XLError.NumberInvalid)]
    [TestCase("BESSELJ(1E-300,1000000)", XLError.NumberInvalid)]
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

    [Test]
    public void Very_large_argument_has_result_zero()
    {
        Assert.AreEqual(0, (double)XLWorkbook.EvaluateExpr("BESSELK(1E300,1000000)"));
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
