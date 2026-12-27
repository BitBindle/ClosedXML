using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
[Issue("20")]
public class StatisticalDistributionTests
{
    // The expected values have 16 digits. They are calculated with a library for numbers with 60 digits (mpmath).
    [TestCase("GAMMA(0.5)", 1.772453850905516)]
    [TestCase("GAMMA(171.5)", 9.483367566824799E+307)]
    [TestCase("GAMMA(-3.75)", 0.2678661288614166)]
    [TestCase("GAMMA(-0.0001)", -10000.57731457958)]
    [TestCase("GAMMA(1E-10)", 9999999999.422784)]
    [TestCase("GAMMA(-170.5)", -3.312739521538607E-308)]
    [TestCase("GAMMALN(0.001)", 6.907178885383854)]
    [TestCase("GAMMALN(1.00001)", -5.772074402750483E-6)]
    [TestCase("GAMMALN(1.99999)", -4.227811104241674E-6)]
    [TestCase("GAMMALN(2.6)", 0.3574118635489798)]
    [TestCase("GAMMALN.PRECISE(9.5)", 11.68933342079727)]
    [TestCase("GAMMALN.PRECISE(1E10)", 220258509288.8106)]
    [TestCase("GAMMA.DIST(0.01,20,1,TRUE)", 4.071357979530877E-59)]
    [TestCase("GAMMA.DIST(30,0.25,3,FALSE)", 7.422545204579018E-7)]
    [TestCase("GAMMA.DIST(990,1000,1,TRUE)", 0.3795213785379639)]
    [TestCase("GAMMA.DIST(2E8,1E8,2,TRUE)", 0.5000132980760141)]
    [TestCase("GAMMA.DIST(1.9998E8,1E8,2,TRUE)", 0.1586552535281438)]
    [TestCase("GAMMA.DIST(1E-300,0.0001,1,TRUE)", 0.9333081635761172)]
    [TestCase("GAMMA.INV(1E-50,3,2)", 7.829735282337727E-17)]
    [TestCase("GAMMA.INV(0.9999999999,0.5,1)", 20.91072810149139)]
    [TestCase("GAMMA.INV(0.3,5000,1)", 4962.679004917484)]
    [TestCase("CHISQ.DIST(0.5,1,TRUE)", 0.5204998778130465)]
    [TestCase("CHISQ.DIST(1E-20,3,TRUE)", 2.659615202676218E-31)]
    [TestCase("CHISQ.DIST(100,80,FALSE)", 8.599852478731192E-3)]
    [TestCase("CHISQ.DIST.RT(1000,10)", 1.87029072091595E-208)]
    [TestCase("CHISQ.DIST.RT(1400,1)", 2.101014516264217E-306)]
    [TestCase("CHIDIST(30,100)", 0.9999999999990944)]
    [TestCase("CHISQ.DIST.RT(1000050000,1E9)", 0.1317770343510412)]
    [TestCase("CHISQ.INV(1E-12,4)", 2.828428458080388E-6)]
    [TestCase("CHIINV(0.999,1)", 1.570797149262493E-6)]
    [TestCase("BETA.DIST(1E-5,3,4,TRUE)", 1.999955000359999E-14)]
    [TestCase("BETA.DIST(0.999,30,0.5,TRUE)", 0.807237306159537)]
    [TestCase("BETA.DIST(0.3,200,300,TRUE)", 1.049698524329295E-6)]
    [TestCase("BETA.DIST(0.3,200,300,FALSE)", 2.596221552240858E-4)]
    [TestCase("BETA.DIST(0.5,0.001,0.001,TRUE)", 0.5)]
    [TestCase("BETA.INV(1E-30,2,5)", 2.581988897471612E-16)]
    [TestCase("BETA.INV(0.4,0.1,0.2)", 4.597127961279407E-3)]
    [TestCase("BETA.INV(0.75,500,20)", 0.9675032587247069)]
    [TestCase("F.DIST(2.5,3,7,TRUE)", 0.8564905437210608)]
    [TestCase("F.DIST(1E-6,5,2,TRUE)", 9.882055925060847E-15)]
    [TestCase("F.DIST(3,4,9,FALSE)", 0.05949525322960409)]
    [TestCase("F.DIST.RT(100,20,30)", 4.039258841900027E-22)]
    [TestCase("F.DIST.RT(1E12,3,2)", 9.999999999991667E-13)]
    [TestCase("FDIST(1.001,1000,2000)", 0.490293670163377)]
    [TestCase("F.INV.RT(1E-20,4,6)", 11052092.62092113)]
    [TestCase("F.INV(0.001,12,1)", 0.05363851051490185)]
    [TestCase("FINV(0.6,1,1)", 0.5278640450004207)]
    [TestCase("T.DIST(-40,5,TRUE)", 9.205981085886477E-8)]
    [TestCase("T.DIST(-1E150,1,TRUE)", 3.183098861837907E-151)]
    [TestCase("T.DIST(0.5,1000000,TRUE)", 0.6914624062638143)]
    [TestCase("T.DIST(-9,2.9,FALSE)", 1.322460963731209E-3)]
    [TestCase("T.DIST(2,1E10,FALSE)", 0.05399096652263647)]
    [TestCase("T.DIST.RT(30,200)", 2.862080604413926E-76)]
    [TestCase("T.DIST.2T(1E-9,4)", 1)] // Excel uses the square of the first argument
    [TestCase("T.DIST.2T(1E30,3)", 2.205315581687168E-90)]
    [TestCase("TDIST(3.5,12,1)", 2.190934715874074E-3)]
    [TestCase("T.INV(1E-100,4)", -1.316074012952492E+25)]
    [TestCase("T.INV(0.4999999,9)", -2.577087723722015E-7)]
    [TestCase("T.INV.2T(1E-250,1)", 6.366197723675813E+249)]
    [TestCase("T.INV.2T(0.001,1000000)", 3.290536461259913)]
    [TestCase("TINV(0.99,3)", 0.01360405469103669)]
    [TestCase("EXPON.DIST(1E-15,2,TRUE)", 1.999999999999998E-15)]
    [TestCase("EXPONDIST(3,0.5,FALSE)", 0.1115650800742149)]
    [TestCase("WEIBULL.DIST(0.001,5,1,TRUE)", 9.999999999999996E-16)]
    [TestCase("WEIBULL(2,1.5,3,FALSE)", 0.2368778222828562)]
    [TestCase("LOGNORM.DIST(1E-10,1,2,TRUE)", 1.519503830359782E-33)]
    [TestCase("LOGNORM.DIST(5,1,2,FALSE)", 0.038084403129689)]
    [TestCase("LOGNORM.INV(1E-9,1,2)", 1.677511482679712E-5)]
    [TestCase("CONFIDENCE(1E-10,2,100)", 1.293390217448103)]
    [TestCase("CONFIDENCE.T(0.01,2,5)", 4.118027642878693)]
    [TestCase("GAUSS(-1.5)", -0.4331927987311419)]
    [TestCase("PHI(-6)", 6.075882849823285E-9)]
    [TestCase("HYPGEOM.DIST(3,50,1000,1000000,FALSE)", 1.864627639209344E-5)]
    [TestCase("HYPGEOM.DIST(60,100,600,1000,TRUE)", 0.5405439827492482)]
    [TestCase("HYPGEOM.DIST(120,1900,150,2000,TRUE)", 3.87620925992804E-12)]
    [TestCase("HYPGEOMDIST(0,999999,1,1000000)", 1E-6)]
    [TestCase("HYPGEOM.DIST(30,40,30,40,TRUE)", 1)]
    [TestCase("NEGBINOM.DIST(1000,30,0.001,FALSE)", 6.397889405232326E-35)]
    [TestCase("NEGBINOM.DIST(3,200,0.5,TRUE)", 1.084677785946475E-55)]
    [TestCase("NEGBINOMDIST(0,5,0.1)", 1E-5)]
    [TestCase("POISSON.DIST(500,1000,TRUE)", 8.30383406699052E-69)]
    [TestCase("POISSON.DIST(1500,1000,FALSE)", 1.054854784211731E-49)]
    [TestCase("POISSON.DIST(2E8,2E8,TRUE)", 0.5000188063194396)]
    [TestCase("BINOM.DIST.RANGE(100,0.1,40,100)", 2.945529793746528E-15)]
    [TestCase("BINOM.DIST.RANGE(5000,0.5,2400,2600)", 0.9955295590376433)]
    [TestCase("BINOM.DIST.RANGE(2000,0.3,900)", 9.556632164703344E-46)]
    [TestCase("BINOM.DIST.RANGE(5,0.4,2,)", 0.34559999999999996)]
    [TestCase("NORM.S.DIST(-20,TRUE)", 2.753624118606234E-89)]
    [TestCase("NORM.S.DIST(1.5,FALSE)", 0.1295175956658917)]
    public void Distribution_is_accurate(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), Math.Abs(expected) * 1e-12);
    }

    [TestCase("BETADIST(2,8,10,1,3)", 0.6854706, 1e-7)]
    [TestCase("BETA.DIST(2,8,10,TRUE,1,3)", 0.6854706, 1e-7)]
    [TestCase("BETA.DIST(2,8,10,FALSE,1,3)", 1.4837646, 1e-7)]
    [TestCase("BETAINV(0.685470581,8,10,1,3)", 2, 1e-8)]
    [TestCase("BETA.INV(0.685470581,8,10,1,3)", 2, 1e-8)]
    [TestCase("BINOM.DIST.RANGE(60,0.75,48)", 0.084, 1e-3)]
    [TestCase("BINOM.DIST.RANGE(60,0.75,45,50)", 0.524, 1e-3)]
    [TestCase("BINOM.INV(6,0.5,0.75)", 4, 0)]
    [TestCase("CRITBINOM(6,0.5,0.75)", 4, 0)]
    [TestCase("CHIDIST(18.307,10)", 0.0500006, 1e-7)]
    [TestCase("CHISQ.DIST(0.5,1,TRUE)", 0.52049988, 1e-8)]
    [TestCase("CHISQ.DIST(2,3,FALSE)", 0.20755375, 1e-8)]
    [TestCase("CHISQ.DIST.RT(18.307,10)", 0.0500006, 1e-7)]
    [TestCase("CHIINV(0.050001,10)", 18.306973, 1e-6)]
    [TestCase("CHISQ.INV(0.93,1)", 3.283020286, 1e-9)]
    [TestCase("CHISQ.INV(0.6,2)", 1.832581464, 1e-9)]
    [TestCase("CHISQ.INV.RT(0.050001,10)", 18.306973, 1e-6)]
    [TestCase("CONFIDENCE(0.05,2.5,50)", 0.692952, 1e-6)]
    [TestCase("CONFIDENCE.NORM(0.05,2.5,50)", 0.692952, 1e-6)]
    [TestCase("CONFIDENCE.T(0.05,1,50)", 0.284196855, 1e-9)]
    [TestCase("EXPON.DIST(0.2,10,TRUE)", 0.86466472, 1e-8)]
    [TestCase("EXPONDIST(0.2,10,FALSE)", 1.35335283, 1e-8)]
    [TestCase("FDIST(15.20686486,6,4)", 0.01, 1e-9)]
    [TestCase("F.DIST(15.2069,6,4,TRUE)", 0.99, 1e-7)]
    [TestCase("F.DIST(15.2069,6,4,FALSE)", 0.0012238, 1e-7)]
    [TestCase("F.DIST.RT(15.2068649,6,4)", 0.01, 1e-9)]
    [TestCase("FINV(0.01,6,4)", 15.206865, 1e-6)]
    [TestCase("F.INV(0.01,6,4)", 0.10930991, 1e-8)]
    [TestCase("F.INV.RT(0.01,6,4)", 15.20686, 1e-5)]
    [TestCase("GAMMA(2.5)", 1.329, 1e-3)]
    [TestCase("GAMMA(-3.75)", 0.268, 1e-3)]
    [TestCase("GAMMADIST(10.00001131,9,2,FALSE)", 0.032639, 1e-6)]
    [TestCase("GAMMA.DIST(10.00001131,9,2,TRUE)", 0.068094, 1e-6)]
    [TestCase("GAMMAINV(0.068094,9,2)", 10.0000112, 1e-7)]
    [TestCase("GAMMA.INV(0.068094,9,2)", 10.0000112, 1e-7)]
    [TestCase("GAMMALN(4)", 1.7917595, 1e-7)]
    [TestCase("GAMMALN.PRECISE(4)", 1.7917595, 1e-7)]
    [TestCase("GAUSS(2)", 0.47725, 1e-5)]
    [TestCase("HYPGEOMDIST(1,4,8,20)", 0.3633, 1e-4)]
    [TestCase("HYPGEOM.DIST(1,4,8,20,TRUE)", 0.4654, 1e-4)]
    [TestCase("HYPGEOM.DIST(1,4,8,20,FALSE)", 0.3633, 1e-4)]
    [TestCase("LOGNORMDIST(4,3.5,1.2)", 0.0390836, 1e-7)]
    [TestCase("LOGNORM.DIST(4,3.5,1.2,TRUE)", 0.0390836, 1e-7)]
    [TestCase("LOGNORM.DIST(4,3.5,1.2,FALSE)", 0.0176176, 1e-7)]
    [TestCase("LOGINV(0.039084,3.5,1.2)", 4.0000252, 1e-7)]
    [TestCase("LOGNORM.INV(0.039084,3.5,1.2)", 4.0000252, 1e-7)]
    [TestCase("NEGBINOMDIST(10,5,0.25)", 0.0550487, 1e-7)]
    [TestCase("NEGBINOM.DIST(10,5,0.25,TRUE)", 0.3135141, 1e-7)]
    [TestCase("NEGBINOM.DIST(10,5,0.25,FALSE)", 0.0550487, 1e-7)]
    [TestCase("NORM.DIST(42,40,1.5,TRUE)", 0.9087888, 1e-7)]
    [TestCase("NORM.DIST(42,40,1.5,FALSE)", 0.10934, 1e-5)]
    [TestCase("NORM.INV(0.908789,40,1.5)", 42.000002, 1e-6)]
    [TestCase("NORM.S.DIST(1.333333,TRUE)", 0.908788726, 1e-9)]
    [TestCase("NORM.S.DIST(1.333333,FALSE)", 0.164010148, 1e-9)]
    [TestCase("NORM.S.INV(0.908789)", 1.3333347, 1e-7)]
    [TestCase("PHI(0.75)", 0.301137432, 1e-9)]
    [TestCase("POISSON.DIST(2,5,TRUE)", 0.124652, 1e-6)]
    [TestCase("POISSON.DIST(2,5,FALSE)", 0.084224, 1e-6)]
    [TestCase("TDIST(1.959999998,60,2)", 0.05464493, 1e-8)]
    [TestCase("TDIST(1.959999998,60,1.9999999)", 0.05464493, 1e-8)]
    [TestCase("TDIST(1.959999998,60,1)", 0.027322465, 1e-9)]
    [TestCase("T.DIST(60,1,TRUE)", 0.99469533, 1e-8)]
    [TestCase("T.DIST(8,3,FALSE)", 0.00073691, 1e-8)]
    [TestCase("T.DIST.2T(1.959999998,60)", 0.054645, 1e-6)]
    [TestCase("T.DIST.RT(1.959999998,60)", 0.027322, 1e-6)]
    [TestCase("TINV(0.05464,60)", 1.96, 1e-4)]
    [TestCase("T.INV(0.75,2)", 0.8164966, 1e-7)]
    [TestCase("T.INV.2T(0.546449,60)", 0.606533, 1e-6)]
    [TestCase("WEIBULL(105,20,100,TRUE)", 0.929581, 1e-6)]
    [TestCase("WEIBULL.DIST(105,20,100,FALSE)", 0.035589, 1e-6)]
    public void Example_from_documentation(string formula, double expected, double tolerance)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), tolerance);
    }

    [TestCase("BETADIST(0,2,3)", 0)]
    [TestCase("BETADIST(1,2,3)", 1)]
    [TestCase("BETADIST(-1,2,3,-1,)", 0)]
    [TestCase("BETA.DIST(0,2,3,FALSE)", 0)]
    [TestCase("BETA.DIST(3,3,1,FALSE,1,3)", 0)]
    [TestCase("BETA.DIST(1,3,2,FALSE)", 0)]
    [TestCase("CHIDIST(0,1)", 1)]
    [TestCase("CHISQ.DIST(0,1,TRUE)", 0)]
    [TestCase("CHISQ.DIST(0,2,FALSE)", 0.5)]
    [TestCase("CHISQ.DIST(0,3,FALSE)", 0)]
    [TestCase("CHISQ.INV(0,3)", 0)]
    [TestCase("CHISQ.INV.RT(1,3)", 0)]
    [TestCase("EXPON.DIST(0,2,TRUE)", 0)]
    [TestCase("EXPON.DIST(0,2,FALSE)", 2)]
    [TestCase("FDIST(0,1,1)", 1)]
    [TestCase("F.DIST(0,1,1,TRUE)", 0)]
    [TestCase("F.DIST(0,2,5,FALSE)", 1)]
    [TestCase("F.DIST(0,3,5,FALSE)", 0)]
    [TestCase("F.INV(0,3,5)", 0)]
    [TestCase("F.INV.RT(1,3,5)", 0)]
    [TestCase("GAMMA(1)", 1)]
    [TestCase("GAMMA(5)", 24)]
    [TestCase("GAMMADIST(0,2,2,FALSE)", 0)]
    [TestCase("GAMMADIST(1E290,2,1E-10,TRUE)", 1)]
    [TestCase("GAMMAINV(0,2,2)", 0)]
    [TestCase("GAMMAINV(0.5,0.0001,1)", 0)] // The value is too small for a double
    [TestCase("GAMMALN(1)", 0)]
    [TestCase("GAMMALN(2)", 0)]
    [TestCase("GAUSS(0)", 0)]
    [TestCase("GAUSS(100)", 0.5)]
    [TestCase("HYPGEOMDIST(5,4,8,20)", 0)] // Excel has a probability for each number of successes that is not negative
    [TestCase("HYPGEOMDIST(4,8,3,20)", 0)]
    [TestCase("HYPGEOM.DIST(1,15,8,20,TRUE)", 0)] // 15 items have at least 3 successes
    [TestCase("HYPGEOM.DIST(0,0,8,20,TRUE)", 1)]
    [TestCase("HYPGEOM.DIST(0,4,0,20,TRUE)", 1)]
    [TestCase("HYPGEOM.DIST(0,0,0,0,TRUE)", 1)]
    [TestCase("POISSON.DIST(0,800,FALSE)", 0)]
    [TestCase("T.DIST(0,3,TRUE)", 0.5)]
    [TestCase("T.DIST(1E150,3,FALSE)", 0)]
    [TestCase("T.DIST(1E150,3,TRUE)", 1)]
    [TestCase("T.DIST.2T(0,1)", 1)]
    [TestCase("T.DIST.2T(0,2)", 1)]
    [TestCase("T.INV(0.5,1)", 0)]
    [TestCase("T.INV(0.5,7)", 0)]
    [TestCase("T.INV.2T(1,7)", 0)]
    [TestCase("WEIBULL(0,1,4,FALSE)", 0)]
    [TestCase("WEIBULL.DIST(745,1,1,FALSE)", 0)] // The exact result has less than the 53 bits of a double
    [TestCase("WEIBULL.DIST(502681,0.5,1,FALSE)", 0)]
    [TestCase("EXPON.DIST(745,1,FALSE)", 0)]
    [TestCase("WEIBULL(0,2,4,FALSE)", 0)]
    [TestCase("WEIBULL(0,2,4,TRUE)", 0)]
    [TestCase("WEIBULL(1E100,3,1,FALSE)", 0)]
    [TestCase("BINOM.DIST.RANGE(0,0.5,0)", 1)]
    [TestCase("BINOM.DIST.RANGE(5,0.5,0,5)", 1)]
    [TestCase("BINOM.DIST.RANGE(5,1,0,4)", 0)]
    [TestCase("BINOM.INV(0,0.5,0.5)", 0)]
    public void Value_at_limit(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1e-15);
    }

    // The density is infinite.
    [TestCase("BETA.DIST(0,0.5,3,FALSE)")]
    [TestCase("BETA.DIST(1,3,0.5,FALSE)")]
    [TestCase("CHISQ.DIST(0,1,FALSE)")]
    [TestCase("F.DIST(0,1,5,FALSE)")]
    [TestCase("GAMMA.DIST(0,0.5,1,FALSE)")]
    [TestCase("WEIBULL.DIST(0,0.5,1,FALSE)")]
    // The value is infinite.
    [TestCase("CHIINV(0,3)")]
    [TestCase("CHISQ.INV(1,3)")]
    [TestCase("FINV(0,3,5)")]
    [TestCase("F.INV(1,3,5)")]
    [TestCase("GAMMA.INV(1,3,5)")]
    [TestCase("T.INV(1,5)")]
    [TestCase("GAMMA(172)")]
    [TestCase("GAMMALN(1E308)")]
    // An argument is out of its limits.
    [TestCase("BETADIST(0.5,0,1)")]
    [TestCase("BETADIST(0.5,1,0)")]
    [TestCase("BETADIST(-0.1,1,1)")]
    [TestCase("BETADIST(1.1,1,1)")]
    [TestCase("BETADIST(2,1,1,2,2)")]
    [TestCase("BETA.INV(0,1,1)")]
    [TestCase("BETA.INV(1.1,1,1)")]
    [TestCase("BETA.INV(0.5,0,1)")]
    [TestCase("BETA.INV(0.5,1,0)")]
    [TestCase("BETA.INV(0.5,1,1,2,2)")]
    [TestCase("BINOM.DIST.RANGE(-1,0.5,0)")]
    [TestCase("BINOM.DIST.RANGE(2147483647,0.5,0)")]
    [TestCase("BINOM.DIST.RANGE(5,-0.1,0)")]
    [TestCase("BINOM.DIST.RANGE(5,1.1,0)")]
    [TestCase("BINOM.DIST.RANGE(5,0.5,-1)")]
    [TestCase("BINOM.DIST.RANGE(5,0.5,6)")]
    [TestCase("BINOM.DIST.RANGE(5,0.5,3,2)")]
    [TestCase("BINOM.DIST.RANGE(5,0.5,3,6)")]
    [TestCase("BINOM.INV(-1,0.5,0.5)")]
    [TestCase("BINOM.INV(2147483647,0.5,0.5)")]
    [TestCase("BINOM.INV(5,0,0.5)")]
    [TestCase("BINOM.INV(5,1,0.5)")]
    [TestCase("BINOM.INV(5,0.5,0)")]
    [TestCase("CRITBINOM(5,0.5,1)")]
    [TestCase("CHIDIST(-1,3)")]
    [TestCase("CHIDIST(1,0.9)")]
    [TestCase("CHISQ.DIST.RT(1,10000000001)")]
    [TestCase("CHISQ.DIST(-1,3,TRUE)")]
    [TestCase("CHISQ.DIST(1,0,TRUE)")]
    [TestCase("CHISQ.INV(-0.1,3)")]
    [TestCase("CHISQ.INV(1.1,3)")]
    [TestCase("CHIINV(0.5,0)")]
    [TestCase("CONFIDENCE(0,1,5)")]
    [TestCase("CONFIDENCE(1,1,5)")]
    [TestCase("CONFIDENCE(0.5,0,5)")]
    [TestCase("CONFIDENCE.NORM(0.5,1,0.9)")]
    [TestCase("CONFIDENCE.T(0,1,5)")]
    [TestCase("CONFIDENCE.T(0.5,0,5)")]
    [TestCase("CONFIDENCE.T(0.5,2^-1030,5)")]
    [TestCase("CONFIDENCE.T(0.5,1,0)")]
    [TestCase("EXPONDIST(-1,1,TRUE)")]
    [TestCase("EXPON.DIST(1,0,TRUE)")]
    [TestCase("FDIST(-1,1,1)")]
    [TestCase("FDIST(1,0.9,1)")]
    [TestCase("F.DIST.RT(1,1,0.9)")]
    [TestCase("F.DIST.RT(1,10000000001,1)")]
    [TestCase("F.DIST(1,1,10000000001,TRUE)")]
    [TestCase("F.DIST(-1,1,1,TRUE)")]
    [TestCase("FINV(-0.1,1,1)")]
    [TestCase("F.INV(1.1,1,1)")]
    [TestCase("F.INV.RT(0.5,0,1)")]
    [TestCase("GAMMA(0)")]
    [TestCase("GAMMA(-2)")]
    [TestCase("GAMMADIST(-1,1,1,TRUE)")]
    [TestCase("GAMMA.DIST(1,0,1,TRUE)")]
    [TestCase("GAMMA.DIST(1,1,0,TRUE)")]
    [TestCase("GAMMAINV(-0.1,1,1)")]
    [TestCase("GAMMA.INV(1.1,1,1)")]
    [TestCase("GAMMA.INV(0.5,0,1)")]
    [TestCase("GAMMA.INV(0.5,1,0)")]
    [TestCase("GAMMALN(0)")]
    [TestCase("GAMMALN.PRECISE(-0.5)")]
    [TestCase("HYPGEOMDIST(-1,4,8,20)")]
    [TestCase("HYPGEOM.DIST(1,21,8,20,TRUE)")]
    [TestCase("HYPGEOM.DIST(1,4,21,20,TRUE)")]
    [TestCase("NEGBINOM.DIST(3,2,1,TRUE)")]
    [TestCase("NEGBINOM.DIST(3,2,0,TRUE)")]
    [TestCase("LOGNORMDIST(0,1,1)")]
    [TestCase("LOGNORM.DIST(1,1,0,TRUE)")]
    [TestCase("LOGINV(0,1,1)")]
    [TestCase("LOGNORM.INV(1,1,1)")]
    [TestCase("LOGNORM.INV(0.5,1,0)")]
    [TestCase("NEGBINOMDIST(-1,1,0.5)")]
    [TestCase("NEGBINOMDIST(1,0.9,0.5)")]
    [TestCase("NEGBINOM.DIST(1,1,-0.1,TRUE)")]
    [TestCase("NEGBINOM.DIST(1,1,1.1,TRUE)")]
    [TestCase("NORM.DIST(1,1,0,TRUE)")]
    [TestCase("NORM.INV(0,1,1)")]
    [TestCase("NORM.S.INV(1)")]
    [TestCase("POISSON.DIST(-1,1,TRUE)")]
    [TestCase("POISSON.DIST(1,-1,TRUE)")]
    [TestCase("TDIST(-1,5,1)")]
    [TestCase("TDIST(1,0.9,1)")]
    [TestCase("TDIST(1,5,0.9)")]
    [TestCase("TDIST(1,5,3)")]
    [TestCase("TDIST(1,5,2.9999999)")] // Nearly a whole number
    [TestCase("T.DIST(1,0,TRUE)")]
    [TestCase("T.DIST.2T(-1,5)")]
    [TestCase("T.DIST.2T(1,0)")]
    [TestCase("T.DIST.RT(1,0)")]
    [TestCase("TINV(0,5)")]
    [TestCase("TINV(2,5)")]
    [TestCase("T.INV(0,5)")]
    [TestCase("T.INV(1,1)")]
    [TestCase("T.INV.2T(-0.05,10)")]
    [TestCase("T.INV(0.5,0)")]
    [TestCase("T.INV.2T(0.5,0)")]
    [TestCase("WEIBULL(-1,1,1,TRUE)")]
    [TestCase("WEIBULL(1,0,1,TRUE)")]
    [TestCase("WEIBULL.DIST(1,1,0,TRUE)")]
    public void Result_is_num_error(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Blank_cell_is_not_an_omitted_argument()
    {
        using var wb = new XLWorkbook();
        Assert.AreEqual(XLError.NumberInvalid, wb.AddWorksheet().Evaluate("BINOM.DIST.RANGE(5,0.4,2,A9)"));
    }

    // The recorded results of Excel for a probability above 1
    [TestCase("T.INV.2T(1.5,10)", -0.6998120613124317)]
    [TestCase("T.INV.2T(1.0000001,10)", -1.284989018215513E-07)]
    [TestCase("TINV(1.5,5)", -0.7266868438004216)]
    [Issue("336")]
    public void Inverse_of_two_tails_is_negative_for_a_probability_above_1(string formula, double expected)
    {
        Assert.That((double)XLWorkbook.EvaluateExpr(formula), Is.EqualTo(expected).Within(1E-9).Percent);
    }

    [TestCase("T.INV(0,1)")]
    [TestCase("TINV(0,1)")]
    [Issue("336")]
    public void Inverse_of_the_probability_0_divides_by_zero_for_one_degree_of_freedom(string formula)
    {
        Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("GAMMA(\"x\")", XLError.IncompatibleValue)]
    [TestCase("BETA.DIST(0.5,1,1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("BETA.DIST(0.5,1,1,TRUE,\"x\")", XLError.IncompatibleValue)]
    [TestCase("BETA.DIST(0.5,1,1,TRUE,0,\"x\")", XLError.IncompatibleValue)]
    [TestCase("BINOM.DIST.RANGE(5,0.5,1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("HYPGEOM.DIST(1,4,8,20,\"x\")", XLError.IncompatibleValue)]
    [TestCase("NORM.S.DIST(1,\"x\")", XLError.IncompatibleValue)]
    [TestCase("T.DIST(1,#N/A,TRUE)", XLError.NoValueAvailable)]
    [TestCase("CONFIDENCE.T(0.05,1,1)", XLError.DivisionByZero)]
    [TestCase("CONFIDENCE.T(0.05,1,1.9)", XLError.DivisionByZero)]
    public void Result_is_error(string formula, XLError expected)
    {
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("BINOM.DIST.RANGE(9.9,0.5,2.9,5.9)", "BINOM.DIST.RANGE(9,0.5,2,5)")]
    [TestCase("BINOM.INV(9.9,0.5,0.3)", "BINOM.INV(9,0.5,0.3)")]
    [TestCase("CHIDIST(3,2.9)", "CHIDIST(3,2)")]
    [TestCase("CHISQ.DIST(3,2.9,TRUE)", "CHISQ.DIST(3,2,TRUE)")]
    [TestCase("CHISQ.INV(0.3,2.9)", "CHISQ.INV(0.3,2)")]
    [TestCase("CONFIDENCE(0.3,2,2.9)", "CONFIDENCE(0.3,2,2)")]
    [TestCase("CONFIDENCE.T(0.3,2,2.9)", "CONFIDENCE.T(0.3,2,2)")]
    [TestCase("FDIST(3,2.9,3.9)", "FDIST(3,2,3)")]
    [TestCase("F.DIST(3,2.9,3.9,TRUE)", "F.DIST(3,2,3,TRUE)")]
    [TestCase("F.INV(0.3,2.9,3.9)", "F.INV(0.3,2,3)")]
    [TestCase("HYPGEOMDIST(1.9,4.9,8.9,20.9)", "HYPGEOMDIST(1,4,8,20)")]
    [TestCase("NEGBINOMDIST(1.9,4.9,0.3)", "NEGBINOMDIST(1,4,0.3)")]
    [TestCase("POISSON.DIST(1.9,4.9,TRUE)", "POISSON.DIST(1,4.9,TRUE)")]
    [TestCase("TDIST(1.9,4.9,2.9)", "TDIST(1.9,4,2)")]
    [TestCase("T.DIST(1.9,4.9,TRUE)", "T.DIST(1.9,4,TRUE)")]
    [TestCase("T.DIST.RT(1.9,4.9)", "T.DIST.RT(1.9,4)")]
    [TestCase("T.INV(0.3,4.9)", "T.INV(0.3,4)")]
    [TestCase("T.INV.2T(0.3,4.9)", "T.INV.2T(0.3,4)")]
    // The new name of a function
    [TestCase("LOGNORM.DIST(3,1,2,TRUE)", "LOGNORMDIST(3,1,2)")]
    [TestCase("NEGBINOM.DIST(3,4,0.3,FALSE)", "NEGBINOMDIST(3,4,0.3)")]
    [TestCase("HYPGEOM.DIST(1,4,8,20,FALSE)", "HYPGEOMDIST(1,4,8,20)")]
    [TestCase("T.DIST(-3,4,TRUE)", "T.DIST.RT(3,4)")]
    [TestCase("BETA.DIST(0.3,4,5,TRUE)", "BETADIST(0.3,4,5)")]
    [TestCase("F.INV.RT(0.3,4,5)", "FINV(0.3,4,5)")]
    [TestCase("CHISQ.INV.RT(0.3,4)", "CHIINV(0.3,4)")]
    public void Formulas_have_same_result(string formula1, string formula2)
    {
        var expected = XLWorkbook.EvaluateExpr(formula2);
        Assert.IsTrue(expected.IsNumber);
        Assert.AreEqual(expected, XLWorkbook.EvaluateExpr(formula1));
    }

    [Test]
    public void Inverse_gives_argument_of_distribution()
    {
        foreach (var shape1 in new[] { 0.5, 1, 3.5, 40, 2500 })
        {
            foreach (var shape2 in new[] { 0.5, 2, 77, 1E5 })
            {
                foreach (var probability in new[] { 1E-100, 1E-9, 0.01, 0.3, 0.5, 0.7, 0.999999 })
                {
                    // A value near 1 has no digits for the upper tail. Excel can stop too early for a small tail.
                    if (probability is > 1E-50 and < 0.9)
                        AssertProbability(probability, FormattableString.Invariant($"BETA.DIST(BETA.INV({probability:R},{shape1},{shape2}),{shape1},{shape2},TRUE)"));
                    AssertProbability(probability, FormattableString.Invariant($"GAMMA.DIST(GAMMA.INV({probability:R},{shape1},3),{shape1},3,TRUE)"));

                    // Excel has only few digits for 1 degree of freedom, and no result for a very small upper tail.
                    if (probability > (shape1 == 0.5 ? 0.001 : 1E-50))
                        AssertProbability(probability, FormattableString.Invariant($"CHISQ.DIST.RT(CHISQ.INV.RT({probability:R},{2 * shape1}),{2 * shape1})"));

                    // Excel has only an absolute accuracy for 2 degrees of freedom, and it can stop too early for a small tail.
                    if (probability > (shape1 == 1 ? 1E-5 : 1E-50))
                        AssertProbability(probability, FormattableString.Invariant($"F.DIST.RT(F.INV.RT({probability:R},{2 * shape1},{2 + 2 * shape2}),{2 * shape1},{2 + 2 * shape2})"));
                    AssertProbability(probability, FormattableString.Invariant($"T.DIST(T.INV({probability:R},{2 * shape1}),{2 * shape1},TRUE)"));
                    AssertProbability(probability, FormattableString.Invariant($"T.DIST.2T(T.INV.2T({probability:R},{2 * shape1}),{2 * shape1})"));
                }
            }
        }

        static void AssertProbability(double probability, string formula)
        {
            // An error of the last digit of the argument has a larger effect on the probability of a tail.
            Assert.AreEqual(probability, (double)XLWorkbook.EvaluateExpr(formula), probability * 5e-11, formula);
        }
    }

    [TestCase(0, 0.3)]
    [TestCase(1, 0.3)]
    [TestCase(10, 0.999)]
    [TestCase(25, 1E-9)]
    [TestCase(400, 0.02)]
    [TestCase(400, 0.5)]
    [TestCase(3000, 0.7)]
    public void BinomInv_gives_number_of_successes_of_BinomDist(int trials, double successProbability)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        for (var successes = 0; successes <= trials; successes += Math.Max(1, trials / 50))
        {
            var binomDist = FormattableString.Invariant($"BINOM.DIST({successes},{trials},{successProbability},TRUE)");
            var cumulative = (double)ws.Evaluate(binomDist);

            // Several numbers of successes have the same rounded probability near 1.
            if (cumulative is 0 or > 0.99999)
                continue;

            // Excel gives 1 for the probability of 0 successes.
            Assert.AreEqual(Math.Max(1, successes), ws.Evaluate(FormattableString.Invariant($"BINOM.INV({trials},{successProbability},{binomDist})")));
        }
    }

    [TestCase("BINOM.INV(1000000,0.5,1E-300)", 481479)]
    [TestCase("BINOM.INV(1000000,0.5,1-1E-16)", 504091)] // The first tail that is not less, after the rounding
    [TestCase("BINOM.INV(2000000000,0.5,0.5)", 1000000000)]
    [TestCase("BINOM.INV(2000000000,1E-10,0.9)", 1)]
    [TestCase("BINOM.INV(3,0.9999999999,0.5)", 3)]
    // The lower tail is long for a probability near 1.
    [TestCase("BINOM.INV(1000,0.999,1E-300)", 837)]
    [TestCase("BINOM.INV(5000,0.99,1E-200)", 4618)]
    [TestCase("BINOM.INV(100000,0.9999,1E-250)", 99748)]
    public void BinomInv_accepts_large_number_of_trials_and_small_tails(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    // A quotient or a square in the calculation is out of the range of a double. The expected values have 16 digits.
    [TestCase("WEIBULL.DIST(1E300,0.00001,1E-10,TRUE)", 0.6347464650133335)]
    [TestCase("WEIBULL.DIST(1E300,0.00001,1E-10,FALSE)", 3.678700469954830e-306)]
    [TestCase("WEIBULL.DIST(1E-200,0.001,1E200,TRUE)", 0.3284099508721993)]
    [TestCase("WEIBULL.DIST(1E-200,0.001,1E200,FALSE)", 2.673648142301530e196)]
    [TestCase("GAUSS(1E-170)", 3.989422804014327e-171)]
    public void Range_of_double_does_not_change_result(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), Math.Abs(expected) * 1e-11);
    }

    // The tails have many terms, or the terms are 0. Each calculation needs less than a second.
    [TestCase("HYPGEOM.DIST(400000000,1000000000,1000000000,2000000000,TRUE)", 0)]
    [TestCase("HYPGEOM.DIST(600000000,1000000000,1000000000,2000000000,TRUE)", 1)]
    [TestCase("HYPGEOM.DIST(500000000,1000000000,1000000000,2000000000,TRUE)", 0.50001784124)]
    [TestCase("HYPGEOM.DIST(1073741823,1073741823,1073741823,2147483646,TRUE)", 1)]
    [TestCase("BINOM.DIST(400000000,2000000000,0.5,TRUE)", 0)]
    [TestCase("BINOM.DIST(1600000000,2000000000,0.5,TRUE)", 1)]
    [TestCase("BINOM.DIST.RANGE(2147483646,0.5,0,2147483646)", 1)]
    [TestCase("BINOM.DIST.RANGE(2147483646,0.5,1500000000,2147483646)", 0)]
    [TestCase("NEGBINOM.DIST(2000000000,1000000000,0.9,TRUE)", 1)]
    [TestCase("POISSON.DIST(1E15,1E10,TRUE)", 1)]
    [TestCase("POISSON.DIST(1E10,1E15,TRUE)", 0)]
    // The sum of the numbers, or their quotient, is out of the range of a double.
    [TestCase("CHISQ.DIST(1E308,1,TRUE)", 1)]
    [TestCase("GAMMA.DIST(1E308,1E-200,1,TRUE)", 1)]
    [TestCase("GAMMA.DIST(1E10,3,1E-290,FALSE)", 0)]
    [TestCase("GAMMA.DIST(1E-200,0.001,1E200,TRUE)", 0)] // The quotient is 0
    public void Extreme_arguments_do_not_need_much_time(string formula, double expected)
    {
        var stopwatch = Stopwatch.StartNew();
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula), 1e-11);

        // The limit is large, because other tests use the processor at the same time.
        Assert.Less(stopwatch.Elapsed.TotalSeconds, 20);
    }

    [TestCase("BETA.DIST(0.999,EXP(-737),EXP(-737),TRUE)")]
    [TestCase("BETA.DIST(0,1,3,FALSE)")]
    [TestCase("BETA.INV(1E-300,0.001,1)")]
    [TestCase("T.DIST(1E200,3,FALSE)")]
    [TestCase("T.DIST(1E200,3,TRUE)")]
    [TestCase("BETA.INV(0.5,2,2,-1E308,1E308)")]
    [TestCase("BETA.INV(1E-300,1E300,EXP(-737))")]
    [TestCase("GAMMA.DIST(1E308,EXP(-737),1,TRUE)")]
    [TestCase("GAMMA.DIST(1E-200,0.001,1E200,FALSE)")]
    public void Calculation_out_of_range_of_double_is_num_error(string formula)
    {
        // The intermediate results are not finite. The result is an error, not a wrong number.
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [Test]
    public void Item_of_array_can_not_be_infinite()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range("A1:B1").FormulaArrayA1 = "CHISQ.INV({1,0},3)";
        ws.Range("A2:B2").FormulaArrayA1 = "GAMMA({200,3})";
        ws.Range("A3:B3").FormulaArrayA1 = "STANDARDIZE({1E300,1},1,1E-100)";

        for (var row = 1; row <= 3; ++row)
        {
            Assert.AreEqual(XLError.NumberInvalid, ws.Cell(row, 1).Value);
            Assert.IsTrue(ws.Cell(row, 2).Value.IsNumber);
        }
    }

    [Test]
    public void Function_is_calculated_for_each_item_of_array()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("A3").Value = -1;
        ws.Range("B1:B3").FormulaArrayA1 = "CHISQ.DIST.RT(A1:A3,2)";
        ws.Cell("C1").SetDynamicFormulaA1("BETA.DIST({0.25,0.5},1,1,{TRUE;FALSE})");

        Assert.AreEqual(Math.Exp(-0.5), (double)ws.Cell("B1").Value, 1e-15);
        Assert.AreEqual(Math.Exp(-1), (double)ws.Cell("B2").Value, 1e-15);
        Assert.AreEqual(XLError.NumberInvalid, ws.Cell("B3").Value);
        Assert.AreEqual(0.25, (double)ws.Cell("C1").Value, 1e-15);
        Assert.AreEqual(1, (double)ws.Cell("D2").Value, 1e-15);
    }

    [Test]
    public void New_names_have_prefix_in_formula_and_file()
    {
        var formulas = new[]
        {
            "BETA.DIST(0.5,2,2,TRUE)", "BETA.INV(0.5,2,2)", "BINOM.DIST.RANGE(5,0.5,1)", "BINOM.INV(5,0.5,0.5)",
            "CHISQ.DIST(1,2,TRUE)", "CHISQ.DIST.RT(1,2)", "CHISQ.INV(0.5,2)", "CHISQ.INV.RT(0.5,2)", "CHISQ.TEST({1,2},{2,2})",
            "CONFIDENCE.NORM(0.5,1,2)", "CONFIDENCE.T(0.5,1,2)", "COVARIANCE.P({1,2},{2,1})", "COVARIANCE.S({1,2},{2,1})",
            "EXPON.DIST(1,1,TRUE)", "F.DIST(1,1,1,TRUE)", "F.DIST.RT(1,1,1)", "F.INV(0.5,1,1)", "F.INV.RT(0.5,1,1)",
            "F.TEST({1,2},{1,3})", "FORECAST.ETS(4,{1,2,3},{1,2,3})", "FORECAST.ETS.CONFINT(4,{1,2,3},{1,2,3})",
            "FORECAST.ETS.SEASONALITY({1,2,3},{1,2,3})", "FORECAST.ETS.STAT({1,2,3},{1,2,3},1)", "FORECAST.LINEAR(1,{1,2},{1,2})",
            "GAMMA(3)", "GAMMA.DIST(1,1,1,TRUE)",
            "GAMMA.INV(0.5,1,1)", "GAMMALN.PRECISE(3)", "GAUSS(1)", "HYPGEOM.DIST(1,4,8,20,TRUE)", "LOGNORM.DIST(1,1,1,TRUE)",
            "LOGNORM.INV(0.5,1,1)", "MODE.MULT({1,1})", "MODE.SNGL({1,1})", "NEGBINOM.DIST(1,1,0.5,TRUE)",
            "NORM.DIST(1,1,1,TRUE)", "NORM.INV(0.5,1,1)", "NORM.S.DIST(1,TRUE)", "NORM.S.INV(0.6)",
            "PERCENTILE.EXC({1,2,3},0.5)", "PERCENTILE.INC({1,2,3},0.5)", "PERCENTRANK.EXC({1,2,3},2)",
            "PERCENTRANK.INC({1,2,3},2)", "PERMUTATIONA(2,2)", "PHI(1)", "POISSON.DIST(1,1,TRUE)", "QUARTILE.EXC({1,2,3},2)",
            "QUARTILE.INC({1,2,3},2)", "RANK.AVG(Z1,Z1:Z2)", "RANK.EQ(Z1,Z1:Z2)", "SKEW.P({1,2,9})", "T.DIST(1,1,TRUE)",
            "T.DIST.2T(1,1)", "T.DIST.RT(1,1)", "T.INV(0.6,1)", "T.INV.2T(0.5,1)", "T.TEST({1,2},{2,5},2,1)",
            "WEIBULL.DIST(1,1,1,TRUE)", "Z.TEST({1,2},1)"
        };
        using var stream = new MemoryStream();
        var values = new XLCellValue[formulas.Length];
        using (var wb = new XLWorkbook())
        {
            var ws = wb.AddWorksheet();
            ws.Cell("Z1").Value = 1;
            ws.Cell("Z2").Value = 2;
            for (var i = 0; i < formulas.Length; ++i)
            {
                var cell = ws.Cell(i + 1, 1);
                cell.FormulaA1 = formulas[i];
                Assert.AreEqual("_xlfn." + formulas[i], cell.FormulaA1);
                values[i] = cell.Value;
                Assert.IsTrue(values[i].IsNumber, formulas[i]);
            }

            wb.SaveAs(stream, validate: true, evaluateFormulae: true);
        }

        using var loaded = new XLWorkbook(stream);
        loaded.RecalculateAllFormulas();
        var cells = loaded.Worksheet(1).Column(1).CellsUsed().ToArray();
        CollectionAssert.AreEqual(formulas.Select(formula => "_xlfn." + formula), cells.Select(cell => cell.FormulaA1));
        CollectionAssert.AreEqual(values, cells.Select(cell => cell.Value));
    }

    // Excel 2007 knows these names, so they have no prefix.
    [TestCase("BETADIST(0.5,1,1)+BETAINV(0.5,1,1)+CHIDIST(1,1)+CHIINV(0.5,1)+CHITEST(A1:A2,B1:B2)+CONFIDENCE(0.5,1,1)")]
    [TestCase("CRITBINOM(5,0.5,0.5)+EXPONDIST(1,1,TRUE)+FDIST(1,1,1)+FINV(0.5,1,1)+FTEST(A1:A2,B1:B2)+GAMMADIST(1,1,1,TRUE)")]
    [TestCase("GAMMAINV(0.5,1,1)+GAMMALN(1)+HYPGEOMDIST(1,4,8,20)+LOGNORMDIST(1,1,1)+LOGINV(0.5,1,1)+NEGBINOMDIST(1,1,0.5)")]
    [TestCase("TDIST(1,1,1)+TINV(0.5,1)+TTEST(A1:A2,B1:B2,2,2)+WEIBULL(1,1,1,TRUE)+ZTEST(A1:A2,1)+PERCENTRANK(A1:A2,1)")]
    [TestCase("HARMEAN(A1:A2)+KURT(1,2,3,9)+SKEW(1,2,9)+STANDARDIZE(1,1,1)+STEYX({1,2,4},{1,2,3})+TRIMMEAN(A1:A2,0)")]
    [TestCase("PERMUT(3,2)+PROB({1,2},{0.5,0.5},1)+FISHERINV(1)+SUM(FREQUENCY(A1:A2,B1:B2))+SUM(LINEST(A1:A2))+SUM(LOGEST(A1:A2))")]
    [TestCase("SUM(TREND(A1:A2))+SUM(GROWTH(A1:A2))")]
    public void Old_names_have_no_prefix(string formula)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = 1;
        ws.Cell("A2").Value = 2;
        ws.Cell("B1").Value = 3;
        ws.Cell("B2").Value = 5;
        ws.Cell("C1").FormulaA1 = formula;
        Assert.AreEqual(formula, ws.Cell("C1").FormulaA1);
        Assert.IsTrue(ws.Cell("C1").Value.IsNumber);
    }
}
