using System.Linq;
using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// Recorded results of Excel for Windows in the repository DnaCalc/dnacalc. A calculation without the steps of Excel gives
/// different last digits. The results of <see cref="Odd_last_period_accepts_a_coupon_date_in_1900"/> are not recorded.
/// </summary>
[TestFixture]
[Issue("339")]
public class FinancialStepTests
{
    // Excel uses a rate or a type between 0 and 2^-1026 as 0, but the payment functions do not for the type.
    [TestCase("NPER", 10, 1E-310, -100, 1000)]
    [TestCase("NPER", 1000000, 3E-312, -1, 1E6)]
    [TestCase("FV", 1225.0999437136998, 0.05, 24, -100, 1000, 1E-310)]
    [TestCase("FV", 1447.60993808507, 0.05, 24, -100, 1000, -1E-310)]
    [TestCase("PV", 1069.796269152049, 0.05, 24, -100, 1000, 1E-310)]
    [TestCase("PV", 1138.7894781237842, 0.05, 24, -100, 1000, -1E-310)]
    [TestCase("PMT", -69.01990547874952, 0.05, 24, 1000, 0, 1E-310)]
    [TestCase("PMT", -69.01990547874952, 0.05, 24, 1000, 0, -1E-310)]
    [TestCase("NPER", 14.206699082890461, 0.05, -100, 1000, 0, 1E-310)]
    [TestCase("NPER", 13.253227898138054, 0.05, -100, 1000, 0, -1E-310)]
    [TestCase("RATE", 0.086278046763886, 24, -100, 1000, 0, 1E-310)]
    [TestCase("RATE", 0.09823575792976273, 24, -100, 1000, 0, -1E-310)]
    [TestCase("ACCRINT", 39.44444444444445, 43535, 43647, 43824, 0.05, 1000, 4, 4, 1)]
    [TestCase("ACCRINT", 146.7309782608696, 43466, 44197, 44337, 0.0615, 1000, 4, 1, 1)]
    [TestCase("ACCRINT", 24.599999999999998, 43881, 44197, 44026, 0.0615, 1000, 4, 0, 1)]
    [TestCase("AMORLINC", -0.02777777777777778, 10, 59, 60, 2, 0, 1)]
    [TestCase("AMORLINC", -0.0001388888888888889, 1, 59, 60, 0, 0, 0.05)]
    [TestCase("AMORLINC", -1.3888888888888888, 1000, 59, 60, 2, 0, 0.5)]
    [TestCase("AMORLINC", -0.3333333333333333, 2400, 59, 60, 1, 0, 0.05)]
    [TestCase("AMORLINC", -0.2777777777777778, 1000, 59, 60, 0.5, 0, 0.1)]
    [TestCase("AMORLINC", -27.77777777777778, 100000, 59, 60, 1, 0, 0.1)]
    [TestCase("AMORLINC", -2.7777777777777776E-09, 10, 59, 60, 1, 0, 1E-07, 0)]
    [TestCase("AMORLINC", -0.6666666666666666, 2400, 59, 60, 300, 0, 0.1)]
    [TestCase("AMORLINC", -0.0004166666666666667, 1, 59, 60, 1E-07, 0, 0.15)]
    [TestCase("DURATION", 3.7487140125326173, 44043, 45658, 0.06, 0.2, 2, 1)]
    [TestCase("DURATION", 3.4469585961282125, 44076, 45658, 0.08, 0.2, 4, 1)]
    [TestCase("DURATION", 3.7211659111509743, 44121, 45658, 0.06, 0.05, 2, 2)]
    [TestCase("DURATION", 1.2905420519164026, 45233, 45717, 0.045, 0.2, 2, 3)]
    [TestCase("DURATION", 1.465088421537107, 44013, 44562, 0.05, 0.001, 2, 4)]
    [TestCase("EFFECT", 13779.612339822364, 10, 100)]
    [TestCase("EFFECT", 35.99283404414015, 3.75, 48)]
    [TestCase("EFFECT", 2.9564326727404833E-05, 2.9563903808593747E-05, 31)]
    [TestCase("EFFECT", 122661736635232.06, 43.94754204968099, 56.00522309249894)]
    [TestCase("EFFECT", 4.031078525829884E+23, 90.91255982764147, 57.43548048344312)]
    [TestCase("INTRATE", 59.500594562431374, 7799, 7856, 62.072692768123474, 638.844312412741, 1)]
    [TestCase("INTRATE", 4.733109147570786, 17384, 18138, 1139.748403735, 12273.507630307126, 4)]
    [TestCase("INTRATE", -0.035089750465366956, 20759, 30942, 861.4547660916027, 6.415615002224983, 2)]
    [TestCase("INTRATE", 110.53170361119159, 58320, 58668, 25.03820079287937, 2656.445895248135, 1)]
    [TestCase("INTRATE", -0.6519087692584825, 36557, 37116, 91618.20811009184, 37.247730991683525, 4)]
    [TestCase("ISPMT", 1.9762625833649865E+280, 0.0001, 9.999999999999997E-308, 1E-307, -1E+300)]
    [TestCase("ISPMT", -5.329070518200751E+291, -0.075, 1.0000000000000003E-307, 1E-307, 1.7976931348623155E+308)]
    [TestCase("MDURATION", 2.6742920907802827, 45351, 46446, 0.05, 0.1, 2, 1)]
    [TestCase("MDURATION", 10.103845836441897, 46200, 51500, 0.02, 0.1, 1, 2)]
    [TestCase("MDURATION", 1.3598059335557564, 46812, 47361, 0.04, 0.28, 4, 3)]
    [TestCase("MDURATION", 2.738522936692044, 45688, 46812, 0.065, 0.07, 4, 0)]
    [TestCase("MDURATION", 0.7300052399119916, 45261, 45536, 0.09, 0.0001, 2, 3)]
    [TestCase("NOMINAL", 4.58692079185634, 49.8398100158534, 13)]
    [TestCase("NOMINAL", 2.604867878128033, 10.043905090417224, 15)]
    [TestCase("NOMINAL", 9.112710586123285E-13, 9.110490140074035E-13, 2)]
    [TestCase("NOMINAL", 5.329070518200751E-15, 4.6629367034256575E-15, 6)]
    [TestCase("NOMINAL", 4.440892098500626E-15, 3.3306690738754696E-15, 10)]
    [TestCase("NPER", 0, 0.1, 2.2250738585072014E-308, -1E-307)]
    [TestCase("NPER", 6929715043.058353, 1E-07, 2.2250738585072014E-308, 1E-307, -2)]
    [TestCase("NPER", -6981644614.133414, 1E-07, 2.2250738585072014E-308, 360, 1E-307)]
    [TestCase("NPER", 4746.946783875855, 0, -120, 569632.252137723, 1.3619273795630087, 0)]
    [TestCase("NPER", 6976.19565690745, 0, -120, 837142.6268081359, 0.8520207581459737, 0)]
    [TestCase("ODDLYIELD", 0.11255842348314403, 1693, 3437, 1612, 0.086, 91.25, 100, 4, 0)]
    [TestCase("ODDLYIELD", 0.11063463771823774, 2956505, 2958433, 2956424, 0.086, 91.25, 100, 4, 0)]
    [TestCase("PDURATION", 0.02205786862071569, 0.4758836032031536, 9165.8242400018, 9244.86245950772)]
    [TestCase("PDURATION", -15.87341306452405, 0.1279120922317835, 8193.57695088625, 1212.51426720928)]
    [TestCase("PDURATION", 5.409633266079344, 0.14732445949511844, 3708.010194848287, 7798.689965369141)]
    [TestCase("PDURATION", -6.666635197810776, 0.2861548748511792, 8319.607291024151, 1554.1197461261584)]
    [TestCase("PDURATION", -70.77187579775737, 0.09212819932510755, 8700.316377462883, 17.015279857437122)]
    [TestCase("PRICEDISC", 52.87332120807707, 2889, 5288, 0.0937249769111649, 137.54601562430395, 1)]
    [TestCase("PRICEDISC", -16.35483297253319, 42810, 44969, 0.1866893307026271, 136.726200349499, 2)]
    [TestCase("PRICEDISC", -53.12435605255737, 41731, 52103, 0.1653686839470292, 14.37342914293898, 0)]
    [TestCase("PRICEDISC", 57.65248967198262, 39269, 39955, 0.19307834713557437, 90.44353908236464, 0)]
    [TestCase("PRICEDISC", 12.723332091956802, 31372, 33550, 0.06635343610241799, 21.055516100870182, 4)]
    [TestCase("PRICEMAT", -9.98718408256842E+307, 5, 120, 1, 8.988465674311579E+307, 0.075, 0)]
    [TestCase("PRICEMAT", 97.68009768009769, 5, 120, 1, 1.7976931348623157E+308, 0.075, 0)]
    [TestCase("PRICEMAT", 29.89035535256371, 41986, 45533, 41004, 0.04185469369279973, 0.2772584673485829, 1)]
    [TestCase("PRICEMAT", 40.824147470698385, 45751, 50759, 45419, 0.023039850984050748, 0.1541693451897707, 3)]
    [TestCase("PRICEMAT", 28.456310540762054, 44337, 49059, 43861, 0.044732484194190916, 0.29173051367903147, 3)]
    [TestCase("RECEIVED", 55.61181367466141, 21216, 21954, 33.2508890051028, 0.19883545204997335, 0)]
    [TestCase("RECEIVED", 396069.3936485537, 39844, 42157, 205672.840730262, 0.07585863600823049, 3)]
    [TestCase("RECEIVED", 4.374697597173512, 36758, 37245, 4.150089634465194, 0.03795339676312575, 2)]
    [TestCase("RECEIVED", 482614.64585754083, 53751, 55901, 55850.18497771965, 0.15023090824963328, 4)]
    [TestCase("RECEIVED", 4.969581690730825, 51621, 52688, 3.1816070891108987, 0.12323705063779271, 4)]
    [TestCase("RRI", -0.20558211921339076, 1.25, 1, 0.75)]
    [TestCase("RRI", 2.980232283178452E-08, 2, 1, 1.0000000596046463)]
    [TestCase("RRI", -0.4320141475546765, 3, 1, 0.18323673931901863)]
    [TestCase("RRI", -0.7922509232136377, 3, 1, 0.008966383447031313)]
    [TestCase("RRI", -0.4279035824290245, 8, 1, 0.011475029904725534)]
    [TestCase("TBILLEQ", 0.36521370120727426, 0, 1, 0.35985071239469313)]
    [TestCase("TBILLEQ", 0.054897247375159164, 0, 2, 0.05412894793032307)]
    [TestCase("TBILLEQ", 1.3899936808586126, 61, 183, 0.9360590496277774)]
    [TestCase("TBILLEQ", 0.03599223049684645, 41041, 41243, 0.03486517174578312)]
    [TestCase("TBILLEQ", 0.12047567138571401, 44314, 44678, 0.10891560192197038)]
    [TestCase("TBILLPRICE", 100, 0, 99, 1.8158516513760768E+306)]
    [TestCase("TBILLPRICE", 100, 0, 182, 1.7976931348623153E+306)]
    [TestCase("TBILLPRICE", 100, 0, 365, 1.7976931348623157E+308)]
    [TestCase("TBILLPRICE", 100, 40000, 40212, 8.47968459840715E+305)]
    [TestCase("TBILLPRICE", 100, 40000, 40063, 2.853481166448121E+306)]
    [TestCase("TBILLYIELD", 1.2747738284933714, 39782, 39812, 90.3970203563306)]
    [TestCase("TBILLYIELD", 1.6911951615714624, 47208, 47299, 70.0527084766763)]
    [TestCase("TBILLYIELD", 0.393068710413709, 37011, 37375, 71.55962057923816)]
    [TestCase("TBILLYIELD", 1.838703816603359, 39577, 39761, 51.55218604002439)]
    [TestCase("TBILLYIELD", 0.5732725542841748, 48091, 48273, 77.53013040928735)]
    [TestCase("YIELDMAT", 0.059701492537313494, 40080, 40380, 40050, 0.06, 100, 2)]
    [TestCase("YIELDMAT", 0.01094524379406024, 40255, 40653, 40089, 0.011, 100, 3)]
    [TestCase("YIELDMAT", 0.3109426224517942, 30697, 32333, 30057, 0.3528228587688893, 71.15667461588697, 2)]
    [TestCase("YIELDMAT", 1.379838257567738, 27493, 27516, 27106, 0.14121069327242516, 91.49783912484179, 2)]
    [TestCase("YIELDMAT", -0.08301028987827268, 42539, 43415, 42437, 0.0930276930845135, 154.34569554398053, 2)]
    [TestCase("YIELDDISC", 0.08806448327339567, 40816, 45113, 51.566, 105, 4)]
    [TestCase("YIELDDISC", 0.4041809445387361, 43923, 44146, 84.278, 105, 0)]
    public void Result_has_the_digits_of_Excel(string function, double expected, params double[] arguments)
    {
        Assert.AreEqual(expected, (double)Evaluate(function, arguments));
    }

    [TestCase("NPER", XLError.NumberInvalid, -0.1, -2.2250738585072014E-308, 0.5, 0, 2)]
    [TestCase("NPER", XLError.NumberInvalid, 0.5, 2.2250738585072014E-308, -5.562684646268003E-308, 1, 0)]
    [TestCase("ODDLPRICE", XLError.NumberInvalid, 2956505, 2958434, 2956424, 0.086, 0.0625, 100, 2, 1)]
    [TestCase("ODDLPRICE", XLError.NumberInvalid, 2956505, 2958434, 2956424, 0.086, 0.0625, 100, 2, 0)]
    [TestCase("ODDLPRICE", XLError.NumberInvalid, 2957064, 2958159, 2957063, 0.086, 0.0625, 100, 1, 0)] // A coupon date is after 9999
    [TestCase("ODDLYIELD", XLError.NumberInvalid, 2956505, 2958434, 2956424, 0.086, 91.25, 100, 2, 1)]
    [TestCase("ODDLYIELD", XLError.NumberInvalid, 2956505, 2958434, 2956424, 0.086, 91.25, 100, 2, 0)]
    public void Function_has_the_error_of_Excel(string function, XLError expected, params double[] arguments)
    {
        Assert.AreEqual(expected, (XLError)Evaluate(function, arguments));
    }

    [TestCase(666.6666666666666, 0.05, 300, 420)]
    [TestCase(1254.0762336680702, 0.05, 300, 420, 680)]
    [TestCase(664.62323489039, 0.37, 300, 420, 680, -150)]
    [TestCase(1071.904435776468, 0.07777777777777, 300, 420, 680, -150)]
    public void Net_present_value_has_the_digits_of_Excel(double expected, params double[] rateAndPayments)
    {
        Assert.AreEqual(expected, (double)Evaluate("NPV", rateAndPayments));
    }

    [Test]
    public void Net_present_value_with_dates_has_the_digits_of_Excel()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").InsertData(new[] { 10, 20, 30, 20, 20 });
        ws.Cell("B1").InsertData(new[] { 45000, 45182, 45182, 45400, 45400 });
        Assert.AreEqual(46.90696529002072, (double)ws.Evaluate("XNPV(2.5,A1:A5,B1:B5)"));
    }

    [TestCase("XIRR({-100,1000},{45000,48650})", 0.2589254081249238)]
    [TestCase("XIRR({-100,3},{45000,45365},-0.5)", -0.9699999997392297)]
    [TestCase("XIRR({-1000,1000.000019},{45000,45365},-1E-300)", -5E-301)]
    [TestCase("XIRR({-100,100},{45000,45365},3E-308)", 0)]
    [TestCase("DOLLARFR(3E-308,16)", 0)]
    [TestCase("ACCRINTM(40000,40000,0.05,1000,0)", 0)]
    [TestCase("FVSCHEDULE(2,{1E300,1E300})", 0)]
    [TestCase("TBILLEQ(40000,40100,3.6)", 0)]
    [TestCase("TBILLEQ(60,61,360)", 0)]
    [TestCase("TBILLPRICE(40000,40100,3.6)", 0)]
    [TestCase("MIRR({-0.5,-100},0.1,0.1)", -1)]
    [TestCase("MIRR({-1,-2,-3},0.1,1E100)", -1)]
    [TestCase("RRI(2,5,0)", -1)]
    public void Function_has_the_result_of_Excel(string formula, double expected)
    {
        Assert.AreEqual(expected, (double)XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("XIRR({-1000,1000.000021},{45000,45365},-1E-300)")]
    [TestCase("DOLLARDE(1.5,1.5E308)")]
    [TestCase("DOLLARFR(1.5,1.5E308)")]
    [TestCase("MIRR({-0.5,-100},-1E241,-5E-8)")]
    [TestCase("MIRR({0.5,100},1E241,0.1)")]
    [TestCase("MIRR({0.5,100},0.1,-1E241)")]
    [TestCase("MIRR({-1,-2,-3},0.1,-1E241)")]
    [TestCase("RRI(1,5,-5)")]
    [TestCase("RRI(2,-5,5)")]
    [TestCase("TBILLEQ(39538,39538,0.09)")]
    [TestCase("TBILLEQ(40000,40100,3.7)")]
    [TestCase("TBILLPRICE(39538,39538,0.09)")]
    [TestCase("YIELDMAT(39522,39755,39522,0.0625,100,0)")]
    [TestCase("ODDLYIELD(150,20189,100,0.05,95,100,1,0)")]
    [TestCase("ODDLYIELD(150,20089,100,0.05,95,100,1,0)")]
    [TestCase("ODDLYIELD(500,40000,2,0.05,95,100,2,0)")]
    [TestCase("ODDLPRICE(150,20189,100,0.05,0.05,100,1,0)")]
    [TestCase("AMORLINC(0,39679,39813,0,1,0.15,1)")]
    [TestCase("AMORDEGRC(0,39679,39813,0,1,0.15,1)")]
    public void Function_has_the_number_error_of_Excel(string formula)
    {
        Assert.AreEqual(XLError.NumberInvalid, XLWorkbook.EvaluateExpr(formula));
    }

    [TestCase("MIRR({-1;5;0},0.1,1E200)")]
    [TestCase("NPER(1E-20,-100,1000)")] // The sum of 1 and the rate is 1.
    [TestCase("PDURATION(1E-20,5,6)")]
    public void Function_has_the_division_error_of_Excel(string formula)
    {
        Assert.AreEqual(XLError.DivisionByZero, XLWorkbook.EvaluateExpr(formula));
    }

    // The coupon date on or before the last interest date is in 1900. In the test above, it is in 1899.
    [TestCase("ODDLYIELD(150,20188,100,0.05,95,100,1,0)")]
    [TestCase("ODDLYIELD(150,20090,100,0.05,95,100,1,0)")]
    [TestCase("ODDLYIELD(500,40000,28,0.05,95,100,2,0)")]
    [TestCase("ODDLPRICE(150,20188,100,0.05,0.05,100,1,0)")]
    public void Odd_last_period_accepts_a_coupon_date_in_1900(string formula)
    {
        Assert.IsTrue(XLWorkbook.EvaluateExpr(formula).IsNumber);
    }

    [Test]
    public void Modified_rate_of_return_is_a_total_loss_if_the_positive_payment_is_too_small()
    {
        // Excel discounts the first payment to 0, because the discounted payment is not a normal number.
        const int count = 64;
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Range(1, 1, count, 1).Value = 0;
        ws.Cell(1, 1).Value = 2.2250738585072014E-308;
        ws.Cell(count, 1).Value = -2;
        Assert.AreEqual(-1, (double)ws.Evaluate($"MIRR(A1:A{count},-2,0)"));
    }

    private static XLCellValue Evaluate(string function, double[] arguments)
    {
        // A number in a formula has only 15 digits, so the arguments are in cells.
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        var addresses = arguments.Select((argument, i) =>
        {
            var cell = ws.Cell(1, i + 1);
            cell.Value = argument;
            return cell.Address.ToString();
        });
        return ws.Evaluate($"{function}({string.Join(',', addresses)})");
    }
}
