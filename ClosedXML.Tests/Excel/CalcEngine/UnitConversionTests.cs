using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

/// <summary>
/// The numbers are in cells, because a number in a formula has only 15 digits.
/// </summary>
[TestFixture]
[SetCulture("en-US")]
public class UnitConversionTests
{
    // Recorded results of Excel for Windows
    [TestCase(-0.006975384678744921, "Gibit", "Ybit", -7.489762268057227E-18)]
    [TestCase(4.443130941035861, "Yibyte", "ybyte", 5.371415714546897E+48)]
    [TestCase(-777.8614296209021, "kibyte", "zbit", -6.372240831454431E+27)]
    [TestCase(-6.374185646126308E+17, "atm", "psi", -9.36747057410853E+18)]
    [TestCase(100, "km/h", "m/s", 27.777777777777775)]
    [TestCase(1, "cal", "J", 4.1868)]
    [TestCase(-0.09731091136024504, "C", "F", 31.82484035955156)]
    [TestCase(8.788081587261688E-09, "Yg", "lbm", 19374403469929.812)]
    [TestCase(2.4086710982976638E-54, "Esec", "Gsec", 2.4086710982976638E-45)]
    [TestCase(4.547473508864641E-13, "l", "qt", 4.805261639524332E-13)]
    [TestCase(0.001953125, "tsp", "pt", 2.0345052083333332E-05)]
    [TestCase(1, "Pm", "Em", 0.001)]
    [TestCase(1, "hPa", "TPa", 1E-10)]
    [TestCase(1, "usec", "Msec", 1E-12)]
    [TestCase(2147483648d, "l", "tbs", 145230121650.61725)]
    [TestCase(9.984981622773225E-25, "csec", "usec", 9.984981622773226E-21)]
    [TestCase(1.362049038599394E-24, "in", "cm", 3.459604558042461E-24)]
    [TestCase(0.0004882812500000001, "Nmi", "yd", 0.988951088145232)]
    [TestCase(2097151.9999999998, "l", "cup", 8864143.16715193)]
    [TestCase(3.1441298835361237E+22, "hPa", "atm", 3.103014935638908E+19)]
    [TestCase(0.9999999999999999, "ft", "yd", 0.33333333333333326)]
    [TestCase(8.688995558349516E-73, "mg", "hg", 8.688995558349516E-78)]
    [TestCase(6.223015277861143E-61, "oz", "tbs", 1.2446030555722286E-60)]
    [TestCase(2.4906429331266167E-23, "dam", "cm", 2.490642933126617E-20)]
    [TestCase(5.113426760750414E+19, "fPa", "daPa", 5113.426760750414)]
    [TestCase(-3.313822790353412E-66, "tbs", "qt", -5.1778481099272065E-68)]
    [TestCase(-7.412206268854742E-19, "Tl", "tbs", -5.0127302209159454E-05)]
    [TestCase(-2.833990962956723E+24, "Zl", "tbs", -1.9165726951647308E+47)]
    [TestCase(6.204726564836067E-73, "cup", "pl", 1.467965315939268E-61)]
    [TestCase(7.75056378958628E-73, "gal", "kl", 2.93390755017436E-75)]
    [TestCase(1.8162386044312105E-53, "Yl", "nl", 1.8162386044312104E-20)]
    [TestCase(5.4210108624275216E-20, "psi", "atm", 3.688779094997983E-21)]
    [TestCase(1.0000000000000002, "Nmi", "mi", 1.1507794480235427)]
    [TestCase(1.8446744073709556E+19, "gal", "pt", 1.4757395258967645E+20)]
    [TestCase(2.2435811250020484E+52, "Mg", "kg", 2.2435811250020482E+55)]
    [TestCase(-3.265010242967288E-54, "msec", "day", -3.7789470404713984E-62)]
    [TestCase(-5.4210108624275216E-20, "m", "mi", -3.3684599827181266E-23)]
    [TestCase(-29.699430394698737, "F", "K", 238.8725386696118)]
    [TestCase(-3286761638440171.5, "km", "dm", -3.2867616384401715E+19)]
    [TestCase(-3.4028236692093854E+38, "psi", "atm", -2.315484165866996E+37)]
    [TestCase(1, "ft", "yd", 0.3333333333333333)]
    [TestCase(3.128784817942454E-39, "Gm", "fm", 3.128784817942454E-15)]
    [TestCase(16.025790162748716, "Em", "um", 1.6025790162748715E+25)]
    [TestCase(5.369755851248424E+26, "nm", "Pm", 536.9755851248424)]
    [TestCase(-22915915814655.215, "m", "Ym", -2.2915915814655212E-11)]
    [TestCase(1, "Ym3", "am3", 1.0000000000000001E+126)] // Excel does not use the nearest power of 10
    [Issue("339")]
    public void Convert_rounds_each_step_as_Excel(double number, string fromUnit, string toUnit, double expected)
    {
        Assert.AreEqual(expected, Convert(number, fromUnit, toUnit).GetNumber());
    }

    [TestCase(20, "C", "K", 293.15)]
    [TestCase(-273.15, "C", "Rank", 0)]
    [TestCase(20, "cel", "Reau", 16)]
    [TestCase(5, "F", "C", -15)]
    [TestCase(-459.67, "F", "K", 0)]
    [TestCase(0.33, "fah", "Rank", 460)]
    [TestCase(212, "F", "Reau", 80)]
    [TestCase(273.15, "K", "C", 0)]
    [TestCase(273.15, "kel", "F", 32)]
    [TestCase(10, "K", "Rank", 18)]
    [TestCase(373.15, "K", "Reau", 80)]
    [TestCase(491.67, "Rank", "C", 0)]
    [TestCase(459.67, "Rank", "F", 0)]
    [TestCase(18, "Rank", "K", 10)]
    [TestCase(491.67, "Rank", "Reau", 0)]
    [TestCase(80, "Reau", "C", 100)]
    [TestCase(80, "Reau", "F", 212)]
    [TestCase(80, "Reau", "K", 373.15)]
    [TestCase(0, "Reau", "Rank", 491.67)]
    public void Convert_knows_each_pair_of_temperature_scales(double number, string fromUnit, string toUnit, double expected)
    {
        Assert.AreEqual(expected, Convert(number, fromUnit, toUnit).GetNumber(), 1E-12);
    }

    [TestCase(100, "kK", "Rank", 180)]
    [TestCase(100, "Rank", "kK", 0.05555555555555556)] // Excel uses the prefix in this direction
    [TestCase(100, "kK", "Reau", -138.52)]
    [TestCase(100, "Reau", "kK", 398.15)]
    [TestCase(1, "kkel", "MK", 0.001)]
    [Issue("336")]
    public void Convert_ignores_the_prefix_of_a_kelvin_with_some_scales(double number, string fromUnit, string toUnit, double expected)
    {
        Assert.AreEqual(expected, Convert(number, fromUnit, toUnit).GetNumber(), 1E-12);
    }

    [TestCase(1E-300, "eV", "eV")] // The number of ergs is too small
    [TestCase(1E-305, "mK", "uK")]
    [TestCase(1E-307, "m", "km")]
    [TestCase(2.2250738585072014E-308, "Rank", "K")]
    public void Convert_reads_a_very_small_step_as_0(double number, string fromUnit, string toUnit)
    {
        Assert.AreEqual(0, Convert(number, fromUnit, toUnit).GetNumber());
    }

    [TestCase(5E+307, "ell", "yd", 6.25E+307)]
    [TestCase(5E+307, "in^2", "in^2", 5E+307)]
    [TestCase(1E+300, "Ybit", "Yibit", 8.271806125530278E+299)]
    [TestCase(9.99999999999999E+307, "F", "Reau", 4.4444444444444403E+307)]
    public void Convert_has_a_result_when_a_step_is_too_large(double number, string fromUnit, string toUnit, double expected)
    {
        Assert.AreEqual(expected, Convert(number, fromUnit, toUnit).GetNumber());
    }

    [TestCase("pond", "N", 0.00980665)]
    [TestCase("kpond", "N", 9.80665)]
    [TestCase("kmph", "m/s", 447.04)]
    [TestCase("muk_pt", "l", 0.00056826125)]
    public void Convert_knows_the_unit(string fromUnit, string toUnit, double expected)
    {
        Assert.AreEqual(expected, Convert(1, fromUnit, toUnit).GetNumber(), 1E-13);
    }

    [TestCase("m ", "m")]
    [TestCase(" C", "F")]
    [TestCase("kC", "kC")] // Only the scale of kelvin has a prefix
    [TestCase("kRank", "K")]
    [TestCase("C", "m")]
    [TestCase("bar", "Pa")]
    public void Convert_does_not_know_the_unit(string fromUnit, string toUnit)
    {
        Assert.AreEqual(XLError.NoValueAvailable, Convert(1, fromUnit, toUnit).GetError());
    }

    [Test]
    public void Convert_is_an_error_for_a_result_that_is_too_large()
    {
        Assert.AreEqual(XLError.NumberInvalid, Convert(9.99999999999999E+307, "Reau", "F").GetError());
    }

    private static XLCellValue Convert(double number, string fromUnit, string toUnit)
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet();
        ws.Cell("A1").Value = number;
        ws.Cell("B1").Value = fromUnit;
        ws.Cell("C1").Value = toUnit;
        return ws.Evaluate("CONVERT(A1,B1,C1)");
    }
}
