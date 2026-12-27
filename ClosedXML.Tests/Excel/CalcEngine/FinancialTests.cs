using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine
{
    [TestFixture]
    public class FinancialTests
    {
        [TestCase("FV(0.06/12,10,-200,-500,1)", 2581.4033740601362)]
        [TestCase("FV(0.12/12,12,-1000)", 12682.503013196976)]
        [TestCase("FV(0.11/12,35,-2000,,1)", 82846.24637190059)]
        [TestCase("FV(0.06/12,12,-100,-1000,1)", 2301.4018303409139)]
        public void Fv_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [TestCase("FV(0,1,1000)", -1000)] // Zero interest rate
        [TestCase("FV(0,5,10000,5000)", -55000.00)] // Zero interest rate with present value
        [TestCase("FV(-0.4,2,1000)", -1600.00)] // Negative interest rate
        [TestCase("FV(0.01,0.5,1000)", -498.75621120889502)] // Non-integer period
        [TestCase("FV(0.1,-2,1000)", 1735.5371900826453)] // Negative periods
        [TestCase("FV(0.1,2,0,4)", -4.84)] // No PMT, but present value
        [TestCase("FV(0,2,-1000)", 2000.00)] // Negative PMT - money is paid to us
        [TestCase("FV(0.000001,1000,1000)", -1000499.6661481248)] // Small number and high number of periods, check for stability
        public void Fv_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [Test]
        public void Fv_DefaultFutureValueIsZero()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("FV(0.1,2,1000)"), XLWorkbook.EvaluateExpr("FV(0.1,2,1000,0)"));
        }

        [Test]
        public void Fv_DefaultTypeIsZero()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("FV(0.1,5,1000)"), XLWorkbook.EvaluateExpr("FV(0.1,5,1000,0,0)"));
        }

        [Test]
        public void Fv_ZeroPeriodsReturnsPresentValue()
        {
            Assert.AreEqual(-100, XLWorkbook.EvaluateExpr("FV(0.1,0,1000, 100)"));
        }

        [TestCase("IPMT(0.1/12,1,3*12,8000)", -66.666666666666686)]
        [TestCase("IPMT(0.1,3,3,8000)", -292.4471299093658)]
        public void Ipmt_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [TestCase("IPMT(0,1,1,1000)", 0)] // Zero interest rate
        [TestCase("IPMT(0,1,5,10000,5000)", 0)] // Zero interest rate with future value
        [TestCase("IPMT(-0.4,1,2,1000)", 400.00)] // Negative interest rate
        [TestCase("IPMT(0.01,1,0.5,1000)", -10.00)] // Non-integer period
        [TestCase("IPMT(0.01,1,1.4,1000)", -10.00)] // Different non-integer period
        [TestCase("IPMT(0.1,1,2,0,4)", 0)] // No principal, but future value
        [TestCase("IPMT(0.1,1,2,-1000)", 100)] // Negative principal - money is paid to us
        [TestCase("IPMT(0.000001,1,1000,1000)", -0.001)] // Small number and high number of periods, check for stability
        public void Ipmt_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [Test]
        public void Ipmt_DefaultFutureValueIsZero()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("IPMT(0.1,1,2,1000)"), XLWorkbook.EvaluateExpr("IPMT(0.1,1,2,1000,0)"));
        }

        [Test]
        public void Ipmt_DefaultTypeIsZero()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("IPMT(0.1,1,5,1000)"), XLWorkbook.EvaluateExpr("IPMT(0.1,1,5,1000,0,0)"));
        }

        [Test]
        public void Ipmt_ZeroOrNegativePeriodsReturnsNumError()
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("IPMT(0.1,1,0,1000)"));
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("IPMT(0.1,1,-1,1000)"));
        }

        [TestCase(-1)]
        [TestCase(-1.5)]
        [TestCase(-100)]
        public void Ipmt_RateLessOrEqualMinusOneReturnsNumError(double rate)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"IPMT({rate},2,3,1000,10000,1)"));
        }

        [Test]
        public void Ipmt_PeriodOutOfRangeReturnsNumError()
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("IPMT(0.1,0,1,1000)"));
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("IPMT(0.1,2,1,1000)"));
        }

        [TestCase("IRR(A2:A6)", -0.021244848273410961)]
        [TestCase("IRR(A2:A7)", 0.086630948036531622)]
        [TestCase("IRR(A2:A4,-10%)", -0.44350694133474067)]
        public void Irr_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { "Data", -70000, 12000, 15000, 18000, 21000, 26000 });

            var actual = (double)ws.Evaluate(formula);
            Assert.AreEqual(expectedResult, actual, 1e-9);
        }

        [Test]
        public void Irr_IgnoresTextLogicalAndBlankInReference()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { -100, "text", true, Blank.Value, 110 });

            Assert.AreEqual(0.1, (double)ws.Evaluate("IRR(A1:A5)"), 1e-9);
        }

        [TestCase("IRR({100,200})")] // No negative value
        [TestCase("IRR({-100,-200})")] // No positive value
        public void Irr_WithoutResultReturnsNumError(string formula)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void Irr_DoesNotReturnTheErrorOfAnItem()
        {
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("IRR({-100,#DIV/0!,110})"));
        }

        [TestCase("NPER(0.12/12,-100,-1000,10000,1)", 59.673865674294571)]
        [TestCase("NPER(0.12/12,-100,-1000,10000)", 60.082122853761661)]
        [TestCase("NPER(0.12/12,-100,-1000)", -9.5785940398131613)]
        public void Nper_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [TestCase("NPER(0,-100,1000)", 10)] // Zero interest rate
        [TestCase("NPER(0,-100,1000,500)", 15)] // Zero interest rate with future value
        public void Nper_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [TestCase("NPER(0.1,-50,1000)")] // Payment is less than interest, logarithm of negative number
        [TestCase("NPER(-1,-100,1000)")] // Rate less or equal -1
        public void Nper_WithoutResultReturnsNumError(string formula)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        [Issue("339")]
        public void Nper_WithoutRateAndPaymentIsDivisionByZero()
        {
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr("NPER(0,0,1000)"));
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr("NPER(0,EXP(-709),1000)"));
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr("ISPMT(0.1,1,EXP(-709),1000)"));
        }

        [TestCase("NPV(10%,-10000,3000,4200,6800)", 1188.4434123352216)]
        [TestCase("NPV(8%,8000,9200,10000,12000,14500)-40000", 1922.0615549323628)]
        [TestCase("NPV(8%,8000,9200,10000,12000,14500,-9000)-40000", -3749.4650870155206)]
        public void Npv_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [Test]
        public void Npv_ReferenceOnlyCountsNumbers()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").InsertData(new object[] { 110, "text", true, Blank.Value, 121 });

            // Values in the reference that are not numbers are skipped and don't take a period.
            Assert.AreEqual(200, (double)ws.Evaluate("NPV(10%,A1:A5)"), XLHelper.Epsilon);
        }

        [Test]
        public void Npv_PropagatesErrorInReference()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 110;
            ws.Cell("A2").FormulaA1 = "1/0";

            Assert.AreEqual(XLError.DivisionByZero, ws.Evaluate("NPV(10%,A1:A2)"));
        }

        [Test]
        public void Npv_ScalarArgumentsAreConvertedToNumbers()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("NPV(10%,1,110)"), XLWorkbook.EvaluateExpr("NPV(10%,TRUE,\"110\")"));
            Assert.AreEqual(XLError.IncompatibleValue, XLWorkbook.EvaluateExpr("NPV(10%,\"text\")"));
        }

        [Test]
        public void Npv_RateMinusOneReturnsDivisionByZeroError()
        {
            Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr("NPV(-1,100)"));
        }

        [TestCase("PMT(0.08/12,10,10000)", -1037.03208935915)]
        [TestCase("PMT(0.08/12,10,10000,0,1)", -1030.16432717797)]
        public void Pmt_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [Test]
        public void Pmt_PaymentsMustPayForPrincipalAndFutureValue()
        {
            var actual = (double)XLWorkbook.EvaluateExpr("PMT(0,2,5000,10000)");
            Assert.AreEqual(-7500, actual);
        }

        [TestCase("PMT(0,1,1000)", -1000)] // Zero interest rate
        [TestCase("PMT(0,5,10000,5000)", -3000)] // Zero interest rate for 5 years, (10k principal, pay all and have 5k in bank at the end = payment is 3k/year)
        [TestCase("PMT(-0.4,2,1000)", -225)] // Negative interest rate
        [TestCase("PMT(0.01,0.5,1000)", -2014.98756211209)] // Non-integer period
        [TestCase("PMT(0.1,-2,1000)", 476.19047619048)] // Negative periods
        [TestCase("PMT(0.1,2,0,4)", -1.90476190476)] // No principal, but future value
        [TestCase("PMT(0,2,-1000)", 500)] // Negative principal - money is paid to us
        [TestCase("PMT(0.000001,1000,1000)", -1.00050058333321)] // Small number and high number of periods, check for stability
        public void Pmt_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [Test]
        public void Pmt_TypeConvertsNumberToOneOrZero()
        {
            // Spec says "if type is any number other than 0 or 1, #NUM! is returned.", but Excel accepts any number as type
            var formulaFormat = "PMT(0.1,2,1000,500,{0})";
            var zeroType = (double)XLWorkbook.EvaluateExpr(string.Format(formulaFormat, "0"));
            var oneType = (double)XLWorkbook.EvaluateExpr(string.Format(formulaFormat, "1"));
            var nonZeroType = (double)XLWorkbook.EvaluateExpr(string.Format(formulaFormat, "0.000001"));

            Assert.AreNotEqual(zeroType, oneType);
            Assert.AreEqual(oneType, nonZeroType);
        }

        [Test]
        public void Pmt_DefaultFutureValueIsZero()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("PMT(0.1,2,1000)"), XLWorkbook.EvaluateExpr("PMT(0.1,2,1000,0)"));
        }

        [Test]
        public void Pmt_DefaultTypeIsZero()
        {
            Assert.AreEqual(XLWorkbook.EvaluateExpr("PMT(0.1,5,1000)"), XLWorkbook.EvaluateExpr("PMT(0.1,5,1000,0,0)"));
        }

        [Test]
        public void Pmt_ZeroPeriodsReturnsNumError()
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr("PMT(0.1,0,1000)"));
        }

        [TestCase(-1)]
        [TestCase(-1.5)]
        [TestCase(-100)]
        public void Pmt_RateLessOrEqualMinusOneReturnsNumError(double rate)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr($"PMT({rate},1,1000,5000,1)"));
        }

        [TestCase("PV(0.08/12,12*20,500,,0)", -59777.145851187769)]
        public void Pv_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [TestCase("PV(0,10,-100)", 1000)] // Zero interest rate
        [TestCase("PV(0,10,-100,-500)", 1500)] // Zero interest rate with future value
        [TestCase("PV(0.1,2,0,-121)", 100)] // No payment, only future value
        [TestCase("PV(0.1,2,-110,0,1)", 210)] // Payments at the beginning of the period
        public void Pv_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, XLHelper.Epsilon);
        }

        [TestCase("RATE(4*12,-200,8000)", 0.0077014724882333765)]
        [TestCase("RATE(4*12,-200,8000)*12", 0.092417669858800518)]
        public void Rate_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, 1e-9);
        }

        [TestCase("RATE(2,0,-100,121)", 0.1)] // No payment, only future value
        [TestCase("RATE(10,-100,1000)", 0)] // Zero interest rate
        [TestCase("RATE(2,-110,210,0,1)", 0.1)] // Payments at the beginning of the period
        [TestCase("RATE(2,0,-100,121,0,0.5)", 0.1)] // Different guess
        public void Rate_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, 1e-9);
        }

        [TestCase("RATE(0,-100,1000)")] // No period
        [TestCase("RATE(10,100,1000)")] // No solution, all cash flows are positive
        public void Rate_WithoutResultReturnsNumError(string formula)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
        }

        [TestCase("PPMT(0.1/12,1,2*12,2000)", -75.62318600836)]
        [TestCase("PPMT(0.08,10,10,200000)", -27598.05346242135)]
        [TestCase("CUMIPMT(0.09/12,30*12,125000,13,24,0)", -11135.232130750845)]
        [TestCase("CUMIPMT(0.09/12,30*12,125000,1,1,0)", -937.5)]
        [TestCase("CUMPRINC(0.09/12,30*12,125000,13,24,0)", -934.1071234208765)]
        [TestCase("CUMPRINC(0.09/12,30*12,125000,1,1,0)", -68.27827118097583)]
        [TestCase("EFFECT(0.0525,4)", 0.053542667370758)]
        [TestCase("NOMINAL(0.053543,4)", 0.052500319868356)]
        [TestCase("MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.12)", 0.126094130365905)]
        [TestCase("MIRR({-120000,39000,30000,21000},0.1,0.12)", -0.048044655249981)]
        [TestCase("MIRR({-120000,39000,30000,21000,37000,46000},0.1,0.14)", 0.134759111082831)]
        [TestCase("SLN(30000,7500,10)", 2250)]
        [TestCase("SYD(30000,7500,10,1)", 4090.909090909091)]
        [TestCase("SYD(30000,7500,10,10)", 409.0909090909091)]
        [TestCase("DB(1000000,100000,6,1,7)", 186083.33333333334)]
        [TestCase("DB(1000000,100000,6,2,7)", 259639.41666666669)]
        [TestCase("DB(1000000,100000,6,3,7)", 176814.44275)]
        [TestCase("DB(1000000,100000,6,6,7)", 55841.75673602846)]
        [TestCase("DB(1000000,100000,6,7,7)", 15845.098473848071)]
        [TestCase("DDB(2400,300,10*365,1)", 1.315068493150685)]
        [TestCase("DDB(2400,300,10*12,1,2)", 40)]
        [TestCase("DDB(2400,300,10,1,2)", 480)]
        [TestCase("DDB(2400,300,10,2,1.5)", 306)]
        [TestCase("DDB(2400,300,10,10)", 22.1225472)]
        [TestCase("XNPV(0.09,{-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904})", 2086.647602031535)]
        [TestCase("XIRR({-10000,2750,4250,3250,2750},{39448,39508,39751,39859,39904},0.1)", 0.373362535)]
        public void Function_ReferenceExamplesFromExcelDocumentations(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, 1e-8);
        }

        [TestCase("IPMT(0.1,1,12,1000,0,1)", 0)] // No interest before the first payment
        [TestCase("IPMT(0.1,2,2,1000,0,1)", -47.61904761904762)]
        [TestCase("PPMT(0.1,1,2,1000,0,1)", -523.8095238095239)]
        [TestCase("PPMT(0.1,1,2,1000,0,1)+PPMT(0.1,2,2,1000,0,1)", -1000)] // The payments pay back the loan
        [TestCase("PPMT(0,1,4,1000)", -250)]
        [TestCase("CUMIPMT(0.1,2,1000,1,2,1)", -47.61904761904762)]
        [TestCase("CUMPRINC(0.1,2,1000,1,2,1)", -1000)]
        [TestCase("CUMIPMT(0.1,3,1000,2,3,1)-IPMT(0.1,2,3,1000,0,1)-IPMT(0.1,3,3,1000,0,1)", 0)]
        [TestCase("CUMPRINC(0.1,3,1000,2,3,1)-PPMT(0.1,2,3,1000,0,1)-PPMT(0.1,3,3,1000,0,1)", 0)]
        [TestCase("CUMPRINC(0.1,1E+17,1000,1E+16,1E+17,0)", -1000)] // The number of periods has no limit
        [TestCase("CUMIPMT(0.1,1E+17,1000,1,1E+10,0)", -1E+12)]
        [TestCase("SLN(100,200,10)", -10)]
        [TestCase("DB(0,100,5,1)", 0)]
        [TestCase("DB(1000,0,5,1)", 1000)]
        [TestCase("DB(1000,0,5,2)", 0)]
        [TestCase("DB(1000000,100000,6,1)", 319000)] // The default is a full first year
        [TestCase("DDB(1000,0,1,1)", 1000)] // The depreciation can't be more than the cost
        [TestCase("DDB(1000,0,2,2)", 0)]
        [TestCase("DDB(1000,900,10,2)", 0)] // The first period reaches the salvage value
        [TestCase("DDB(1000,100,10,0.5)", 200)]
        [TestCase("EFFECT(0.1,1.9)", 0.1)]
        [TestCase("NOMINAL(0.1,1.9)", 0.1)]
        [TestCase("XNPV(0.1,{-100,110},{1,366.9})", 0)] // The date is truncated
        [TestCase("XIRR({-100,110},{1,366})", 0.1)]
        [TestCase("XIRR({-100,\"110\"},{1,366})", 0.1)]
        [TestCase("XIRR({-1000,10},{1,366})", -0.99)] // The first step of the search goes below the minimum rate
        public void Function_EdgeCases(string formula, double expectedResult)
        {
            var actual = (double)XLWorkbook.EvaluateExpr(formula);
            Assert.AreEqual(expectedResult, actual, 1e-8);
        }

        [TestCase("PPMT(0.1,0,2,1000)", XLError.NumberInvalid)]
        [TestCase("PPMT(0.1,3,2,1000)", XLError.NumberInvalid)]
        [TestCase("PPMT(0.1,1,0,1000)", XLError.NumberInvalid)]
        [TestCase("PPMT(-1,1,2,1000)", XLError.NumberInvalid)]
        [TestCase("CUMIPMT(0,2,1000,1,2,0)", XLError.NumberInvalid)]
        [TestCase("CUMIPMT(0.1,0,1000,1,2,0)", XLError.NumberInvalid)]
        [TestCase("CUMIPMT(0.1,2,0,1,2,0)", XLError.NumberInvalid)]
        [TestCase("CUMIPMT(0.1,2,1000,0,2,0)", XLError.NumberInvalid)]
        [TestCase("CUMIPMT(0.1,2,1000,2,1,0)", XLError.NumberInvalid)]
        [TestCase("CUMIPMT(0.1,2,1000,1,3,0)", XLError.NumberInvalid)]
        [TestCase("CUMPRINC(0.1,2,1000,1,2,2)", XLError.NumberInvalid)]
        [TestCase("CUMPRINC(1E+200,2,1E+200,1,2,0)", XLError.NumberInvalid)] // The payment is too large
        [TestCase("EFFECT(0,4)", XLError.NumberInvalid)]
        [TestCase("EFFECT(0.1,0.9)", XLError.NumberInvalid)]
        [TestCase("EFFECT(1E+200,4)", XLError.NumberInvalid)]
        [TestCase("EFFECT(TRUE,4)", XLError.IncompatibleValue)]
        [TestCase("NOMINAL(0,4)", XLError.NumberInvalid)]
        [TestCase("NOMINAL(0.1,0.9)", XLError.NumberInvalid)]
        [TestCase("MIRR({1,2},0.1,0.1)", XLError.DivisionByZero)]
        [TestCase("MIRR({-1},0.1,0.1)", XLError.DivisionByZero)] // Without a second period, there is no rate
        [TestCase("MIRR({1,-2},-1,0.1)", XLError.DivisionByZero)]
        [TestCase("MIRR({1,#N/A},0.1,0.1)", XLError.NoValueAvailable)]
        [TestCase("SLN(1,2,0)", XLError.DivisionByZero)]
        [TestCase("SYD(1000,-1,10,1)", XLError.NumberInvalid)]
        [TestCase("SYD(1000,1,10,0)", XLError.NumberInvalid)]
        [TestCase("SYD(1000,1,10,11)", XLError.NumberInvalid)]
        [TestCase("SYD(1000,1,10,#N/A)", XLError.NoValueAvailable)]
        [TestCase("DB(-1,1,5,1)", XLError.NumberInvalid)]
        [TestCase("DB(1000,100,5,6)", XLError.NumberInvalid)] // Without an incomplete first year, there is no extra year
        [TestCase("DB(1000,100,5,7,6)", XLError.NumberInvalid)]
        [TestCase("DB(1000,100,5,1,13)", XLError.NumberInvalid)]
        [TestCase("DB(1000,100,5,1,0)", XLError.NumberInvalid)]
        [TestCase("DDB(1000,100,5,6)", XLError.NumberInvalid)]
        [TestCase("DDB(1000,100,5,0)", XLError.NumberInvalid)]
        [TestCase("DDB(1000,100,5,1,0)", XLError.NumberInvalid)]
        [TestCase("XNPV(-0.1,{-100,110},{1,366})", XLError.NumberInvalid)]
        [TestCase("XNPV(0,{-100,110},{1,366})", XLError.NumberInvalid)]
        [TestCase("XNPV(0.1,{-100,110},{366,1})", XLError.NumberInvalid)] // A date before the first date
        [TestCase("XNPV(0.1,{-100,110},{0,365})", XLError.NumberInvalid)]
        [TestCase("XNPV(0.1,{-100,110},{1,2,3})", XLError.NumberInvalid)]
        [TestCase("XNPV(0.1,{-100,110},1)", XLError.NumberInvalid)]
        [TestCase("XNPV(0.1,{-100,110},{1,-1})", XLError.IncompatibleValue)]
        [TestCase("XNPV(0.1,{-100,110},{1,3000000})", XLError.IncompatibleValue)]
        [TestCase("XNPV(0.1,{-100,TRUE},{1,366})", XLError.IncompatibleValue)]
        [TestCase("XNPV(0.1,{-100,110},{1,\"text\"})", XLError.IncompatibleValue)]
        [TestCase("XIRR({100,110},{1,366})", XLError.NumberInvalid)]
        [TestCase("XIRR({-100,-110},{1,366})", XLError.NumberInvalid)]
        [TestCase("XIRR({-1000,200,-10},{1,10,20})", XLError.NumberInvalid)] // No rate gives a net present value of zero
        [TestCase("XIRR({-100,15,-1},{1,2,3})", XLError.NumberInvalid)]
        [TestCase("XIRR({-100,110},{1,366},-1)", XLError.NumberInvalid)]
        [TestCase("XIRR({-100,110},{1,366},-0.999999999)", XLError.NumberInvalid)] // Excel does not search above 0 for a negative guess
        [TestCase("XIRR({-100,#N/A},{1,366})", XLError.NoValueAvailable)]
        public void Function_InvalidArgumentReturnsError(string formula, XLError expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        public void XIrr_ReadsValuesAndDatesFromCells()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = -100;
            ws.Cell("A2").Value = 110;
            ws.Cell("B1").Value = new System.DateTime(2021, 1, 1);
            ws.Cell("B2").Value = new System.DateTime(2022, 1, 1);

            Assert.AreEqual(0.1, (double)ws.Evaluate("XIRR(A1:A2,B1:B2)"), 1e-8);
            Assert.AreEqual(0, (double)ws.Evaluate("XNPV(0.1,A1:A2,B1:B2)"), 1e-9);
        }

        // The expected values are the roots of the equation in the documentation of PV, from a search in an interval.
        [TestCase("RATE(360,-600,100000)", 0.00500582500676)]
        [TestCase("RATE(180,-1000,120000)", 0.00483711543717)]
        [TestCase("RATE(240,-700,100000)", 0.00476122973778)]
        [TestCase("RATE(360,-600,100000,0,1)", 0.00504500404585)]
        [TestCase("RATE(360,-200,100000)", -0.00172915358102)] // The payments are smaller than the loan
        [TestCase("RATE(360,-100,36000,0,0,0)", 0)]
        [TestCase("RATE(360,0,-1000,20000)", 0.00835619827988)]
        [TestCase("RATE(1000,-10,900)", 0.01111093452747)]
        [TestCase("RATE(1000,-30000,100000,0,0,0.35)", 0.3)] // The default guess is too far away
        [Issue("189")]
        public void Rate_finds_the_rate_of_a_long_loan(string formula, double expected)
        {
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1e-11);
        }

        [TestCase("RATE(360,-100,-100)")]
        [TestCase("RATE(360,-100,36000)")] // The value has a large rounding error near the rate zero
        [TestCase("RATE(100000,-10,100,0,0,0.1)")] // The growth is too large
        [TestCase("RATE(180,-1000,120000,0,0,1000)")]
        [TestCase("RATE(360,-600,100000,0,0,1E301)")]
        [TestCase("RATE(360,-600,100000,0,0,1.7E308)")]
        [TestCase("RATE(360,0,-1000,20000,0,1E301)")]
        [TestCase("RATE(360,-600,100000,1E300,0,1E301)")]
        [TestCase("RATE(1E300,-600,100000,1E300,0,-0.9999)")]
        [TestCase("RATE(1,1E308,1E308,-1.7E308,0,1E150)")]
        [TestCase("RATE(1E300,-600,100000,0,0,0)")]
        [TestCase("RATE(360.5,-1,1000,1000,0,0.1)")]
        [TestCase("RATE(360.5,-1,1000,1000,0,-0.9999999999)")]
        [TestCase("RATE(16,20000,-2,0,1)")] // The terms are zero for the rate -1
        [TestCase("RATE(360,-600,100000,0,0,0)")] // The search goes below the rate -1
        [CancelAfter(30_000)]
        [Issue("189")]
        public void Rate_returns_error_when_the_search_has_no_start_or_no_root(string formula)
        {
            Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
        }

        // The growth of the amount is too small or too large for a double, so the sum looks like zero.
        [Test]
        [Issue("189")]
        public void Rate_needs_a_positive_and_a_negative_amount([Values(40, 41, 360, 10000)] int periods, [Values(0, 1)] int type, [Values(1000, -1000)] int amount)
        {
            using var wb = new XLWorkbook();
            foreach (var amounts in new[] { $"0,{amount},0", $"0,0,{amount}", $"{amount},0,0", $"{amount},{amount},{amount}", "0,0,0" })
            {
                foreach (var guess in new[] { "0.1", "10", "-0.99", "-0.9999999999" })
                {
                    var formula = $"RATE({periods},{amounts},{type},{guess})";
                    if (periods < 50 && guess == "-0.99" && amounts == $"0,{amount},0")
                    {
                        // Excel does not look at the signs. The balance is almost zero near the rate -1.
                        Assert.That((double)wb.Evaluate(formula), Is.InRange(-0.9998, -0.9996), formula);
                        continue;
                    }

                    Assert.AreEqual(XLError.NumberInvalid, wb.Evaluate(formula), formula);
                }
            }
        }

        [TestCase("0")]
        [TestCase("-1E-300")]
        [TestCase("1E-300")]
        [TestCase("1E-13")]
        [Issue("189")]
        public void Rate_of_a_long_loan_is_the_same_for_a_guess_that_is_near_zero(string guess)
        {
            Assert.AreEqual(0.00483711543717, (double)XLWorkbook.EvaluateExpr($"RATE(180,-1000,120000,0,0,{guess})"), 1e-11);
        }

        [TestCase("DOLLARDE(1.02,16)", 1.125, 1e-13)]
        [TestCase("DOLLARDE(1.1,32)", 1.3125, 1e-13)]
        [TestCase("DOLLARFR(1.125,16)", 1.02, 1e-13)]
        [TestCase("DOLLARFR(1.125,32)", 1.04, 1e-13)]
        [TestCase("FVSCHEDULE(1,{0.09,0.11,0.1})", 1.33089, 1e-13)]
        [TestCase("PDURATION(2.5%,2000,2200)", 3.86, 5e-3)]
        [TestCase("PDURATION(0.025/12,1000,1200)", 87.6, 5e-2)]
        [TestCase("RRI(96,10000,11000)", 0.0009933, 5e-8)]
        [Issue("20")]
        public void Rate_and_price_functions_give_the_results_of_the_Microsoft_documentation(string formula, double expected, double tolerance)
        {
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), tolerance);
        }

        // The expected values are results of Excel.
        [TestCase("DOLLARDE(2.34,1)", 2.34)]
        [TestCase("DOLLARDE(0.34,17)", 2)]
        [TestCase("DOLLARDE(0.34,20)", 1.7)]
        [TestCase("DOLLARDE(1.02,1)", 1.02)]
        [TestCase("DOLLARDE(-1.5,20)", -3.5)]
        [TestCase("DOLLARDE(0.34,1)", 0.34)]
        [TestCase("DOLLARDE(2.34,17)", 4)]
        [TestCase("DOLLARFR(2.34,17)", 2.0578)]
        [TestCase("DOLLARFR(1.125,16)", 1.02)]
        [TestCase("DOLLARFR(0.34,20)", 0.068)]
        [TestCase("DOLLARFR(2.34,20)", 2.068)]
        [TestCase("DOLLARFR(1.02,1)", 1.02)]
        [TestCase("DOLLARFR(-1.5,20)", -1.1)]
        [TestCase("DOLLARFR(1.02,17)", 1.0034)]
        [TestCase("FVSCHEDULE(100,{0.3;-0.5;0.2;1.3;-0.2})", 143.52)]
        [TestCase("FVSCHEDULE(1E300,{1E300,1})", 0)] // Excel gives 0 for a value that is too large.
        [TestCase("FVSCHEDULE(2,{1E300,1E300,-1})", 0)]
        [TestCase("FVSCHEDULE(-100,{0.3;-0.5;0.2;0;-1.2})", 15.6)]
        [TestCase("FVSCHEDULE(-300,{0.3;-0.5;0.2;1.3;-0.2})", -430.56)]
        [TestCase("FVSCHEDULE(-5.4,{0.3;-0.5;0.2;1.3;-0.2})", -7.75008)]
        [TestCase("FVSCHEDULE(100,{0.13;0.14;-0.2;0.34;-0.12})", 121.5236352)]
        [TestCase("FVSCHEDULE(100,{0.3;-0.5;0.2;0;-1.2})", -15.6)]
        [TestCase("FVSCHEDULE(-100,{0.3;-0.5;0.2;1.3;-0.2})", -143.52)]
        [TestCase("ISPMT(-1,1.3,2,150.5)", 52.675)]
        [TestCase("ISPMT(-1,5,10,150.5)", 75.25)]
        [TestCase("ISPMT(-0.1,1,2.7,-100)", -6.296296296296)]
        [TestCase("ISPMT(-2,1.3,2.7,-5.4)", -5.6)]
        [TestCase("ISPMT(-1.5,1,2,150.5)", 112.875)]
        [TestCase("ISPMT(0.6,2,10,-5.4)", 2.592)]
        [TestCase("ISPMT(-0.4,1,2,100)", 20)]
        [TestCase("PDURATION(0.24092317318260100,300,4000)", 12)]
        [TestCase("PDURATION(0.98822504304098700,10000,2441880)", 8)]
        [TestCase("PDURATION(0.18920711500272100,5000,10000)", 4)]
        [TestCase("PDURATION(0.41421356237309500,250,500)", 2)]
        [TestCase("PDURATION(0.50341274654387500,300,40000)", 12)]
        [TestCase("PDURATION(0.02426318074098920,300,400)", 12)]
        [TestCase("RRI(1,-5,0)", -1)]
        [TestCase("RRI(4,5000,6000)", 0.046635139)]
        [TestCase("RRI(38,300,4000)", 0.070541853)]
        [TestCase("RRI(38,300,40000)", 0.137416281)]
        [TestCase("DOLLARDE(-1.5,17)", -3.941176470588)]
        [TestCase("DOLLARFR(-1.5,17)", -1.085)]
        [TestCase("FVSCHEDULE(1000,0.05)", 1050)]
        [TestCase("FVSCHEDULE(1000,-1.5)", -500)]
        [TestCase("ISPMT(TRUE,7,TRUE,4)", 24)]
        [TestCase("ISPMT(1,1,4,3)", -2.25)]
        [TestCase("ISPMT(,,4,)", 0)]
        [TestCase("PDURATION(TRUE,100,200)", 1)]
        [TestCase("PDURATION(0.5,100,90)", -0.2598510045646644)]
        [TestCase("PDURATION(0.2,\"100\",\"200\")", 3.8017840169239268)]
        [TestCase("RRI(2,3,)", -1)]
        [TestCase("RRI(5,0,0)", 0)]
        [TestCase("RRI(12,-5,-6)", 0.01530947)]
        [TestCase("RRI(0.5,3,4)", 0.7777777777777775)]
        [Issue("20")]
        public void Rate_and_price_functions_give_the_results_of_Excel(string formula, double expected)
        {
            // Some of the results have only 8 or 9 decimal places.
            Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 5e-9);
        }

        [TestCase("DOLLARDE(1.5,-0.5)", XLError.NumberInvalid)]
        [TestCase("DOLLARDE(1.5,0)", XLError.DivisionByZero)]
        [TestCase("DOLLARDE(1.5,0.9)", XLError.DivisionByZero)]
        [TestCase("DOLLARDE(TRUE,16)", XLError.IncompatibleValue)]
        [TestCase("DOLLARFR(1.5,-0.5)", XLError.NumberInvalid)]
        [TestCase("DOLLARFR(1.5,0.9)", XLError.DivisionByZero)]
        [TestCase("DOLLARFR(1.5,\"x\")", XLError.IncompatibleValue)]
        [TestCase("FVSCHEDULE(1,{0.1,\"0.1\"})", XLError.IncompatibleValue)]
        [TestCase("FVSCHEDULE(1,{0.1,TRUE})", XLError.IncompatibleValue)]
        [TestCase("FVSCHEDULE(1,{0.1,#N/A})", XLError.NoValueAvailable)]
        [TestCase("FVSCHEDULE(TRUE,{0.1})", XLError.IncompatibleValue)]
        [TestCase("FVSCHEDULE(#DIV/0!,{0.1})", XLError.DivisionByZero)]
        [TestCase("ISPMT(1,2,0,3)", XLError.DivisionByZero)]
        [TestCase("ISPMT(\"hola\",2,3,4)", XLError.IncompatibleValue)]
        [TestCase("ISPMT(#N/A,1,2,3)", XLError.NoValueAvailable)]
        [TestCase("ISPMT(1E300,1E300,1,1E300)", XLError.NumberInvalid)]
        [TestCase("PDURATION(0,100,200)", XLError.NumberInvalid)]
        [TestCase("PDURATION(0.2,0,200)", XLError.NumberInvalid)]
        [TestCase("PDURATION(0.2,100,-200)", XLError.NumberInvalid)]
        [TestCase("PDURATION(\"hello\",2,3)", XLError.IncompatibleValue)]
        [TestCase("RRI(0,3,4)", XLError.NumberInvalid)]
        [TestCase("RRI(-1,3,4)", XLError.NumberInvalid)]
        [TestCase("RRI(2,,1)", XLError.NumberInvalid)]
        [TestCase("RRI(12,100,-90)", XLError.NumberInvalid)]
        [Issue("20")]
        public void Rate_and_price_functions_have_the_errors_of_Excel(string formula, XLError expected)
        {
            Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
        }

        [Test]
        [Issue("20")]
        public void FvSchedule_ignores_blank_cells_and_has_an_error_for_text_and_logical_values()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 0.1;
            ws.Cell("A3").Value = 0.2;
            ws.Cell("B1").Value = "0.1";
            ws.Cell("C1").Value = true;

            Assert.AreEqual(132, (double)ws.Evaluate("FVSCHEDULE(100,A1:A1048576)"), 1e-10);
            Assert.AreEqual(100, ws.Evaluate("FVSCHEDULE(100,D1:D9)"));
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("FVSCHEDULE(100,A1:B1)"));
            Assert.AreEqual(XLError.IncompatibleValue, ws.Evaluate("FVSCHEDULE(100,C1)"));
        }

        [Test]
        [Issue("20")]
        public void Rate_and_price_functions_give_a_value_for_each_cell_in_an_array_formula()
        {
            using var wb = new XLWorkbook();
            var ws = wb.AddWorksheet();
            ws.Cell("A1").Value = 16;
            ws.Cell("A2").Value = 32;
            ws.Range("B1:B2").FormulaArrayA1 = "DOLLARFR(1.125,+A1:A2)";
            ws.Range("C1:C2").FormulaArrayA1 = "RRI(A1:A2,1,2)";

            Assert.AreEqual(1.02, (double)ws.Cell("B1").Value, 1e-13);
            Assert.AreEqual(1.04, (double)ws.Cell("B2").Value, 1e-13);
            Assert.AreEqual(System.Math.Pow(2, 1 / 16.0) - 1, (double)ws.Cell("C1").Value, 1e-13);
            Assert.AreEqual(System.Math.Pow(2, 1 / 32.0) - 1, (double)ws.Cell("C2").Value, 1e-13);
        }

        [Test]
        [Issue("20")]
        [Issue("339")]
        public void PDuration_uses_the_logarithm_of_the_rounded_growth()
        {
            // Excel calculates ln(1+1E-12), so the result has an error of 1E-4.
            Assert.AreEqual(693085564849.96448, (double)XLWorkbook.EvaluateExpr("PDURATION(1E-12,1,2)"));
        }
    }
}
