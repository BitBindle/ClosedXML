using System;
using System.Collections.Generic;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The names of all functions of Excel, also of the functions that the calculation does not have.
/// </summary>
internal static class FunctionNames
{
    /// <summary>
    /// The functions that are not future functions and that the calculation does not have.
    /// </summary>
    private static readonly string[] MissingFunctions =
    [
        "ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "BAHTTEXT", "BESSELI", "BESSELJ", "BESSELK", "BESSELY",
        "BETADIST", "BETAINV", "CHIDIST", "CHIINV", "CHITEST", "COMPLEX", "CONFIDENCE", "COUPDAYBS", "COUPDAYS",
        "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "CRITBINOM", "CUBEKPIMEMBER", "CUBEMEMBER",
        "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET", "CUBESETCOUNT", "CUBEVALUE", "DELTA", "DISC", "DOLLARDE",
        "DOLLARFR", "DURATION", "ECMA.CEILING", "ERF", "ERFC", "EXPONDIST", "FDIST", "FINDB", "FINV", "FISHERINV",
        "FREQUENCY", "FTEST", "FVSCHEDULE", "GAMMADIST", "GAMMAINV", "GAMMALN", "GESTEP", "GROWTH", "HARMEAN",
        "HYPGEOMDIST", "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS", "IMDIV", "IMEXP", "IMLN",
        "IMLOG10", "IMLOG2", "IMPOWER", "IMPRODUCT", "IMREAL", "IMSIN", "IMSQRT", "IMSUB", "IMSUM", "INTRATE",
        "ISO.CEILING", "ISPMT", "JIS", "KURT", "LENB", "LINEST", "LOGEST", "LOGINV", "LOGNORMDIST", "MDURATION",
        "MIDB", "NEGBINOMDIST", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "PERCENTRANK", "PERMUT",
        "PHONETIC", "PRICE", "PRICEDISC", "PRICEMAT", "PROB", "RECEIVED", "REPLACEB", "RIGHTB", "SEARCHB", "SKEW",
        "STANDARDIZE", "STEYX", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "TDIST", "TINV", "TREND", "TRIMMEAN", "TTEST",
        "VDB", "WEIBULL", "YIELD", "YIELDDISC", "YIELDMAT", "ZTEST",
    ];

    private static readonly Lazy<HashSet<string>> Names = new(() =>
    {
        var names = new HashSet<string>(XLCalcEngine.GetFunctionTable().Names, XLHelper.FunctionComparer);
        names.UnionWith(XLConstants.FutureFunctionMap.Value.Keys);
        names.UnionWith(MissingFunctions);
        return names;
    });

    internal static bool IsFunction(string name) => Names.Value.Contains(name);
}
