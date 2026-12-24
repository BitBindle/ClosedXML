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
        "ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "AREAS", "BAHTTEXT", "BESSELI", "BESSELJ", "BESSELK", "BESSELY",
        "BETADIST", "BETAINV", "CELL", "CHIDIST", "CHIINV", "CHITEST", "COMPLEX", "CONFIDENCE", "COUPDAYBS", "COUPDAYS",
        "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "CRITBINOM", "CUBEKPIMEMBER", "CUBEMEMBER",
        "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET", "CUBESETCOUNT", "CUBEVALUE", "DELTA", "DISC", "DOLLARDE",
        "DOLLARFR", "DURATION", "ECMA.CEILING", "ERF", "ERFC", "EXPONDIST", "FDIST", "FINDB", "FINV", "FISHERINV",
        "FREQUENCY", "FTEST", "FVSCHEDULE", "GAMMADIST", "GAMMAINV", "GAMMALN", "GESTEP", "GETPIVOTDATA", "GROWTH", "HARMEAN",
        "HYPGEOMDIST", "IMABS", "IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS", "IMDIV", "IMEXP", "IMLN",
        "IMLOG10", "IMLOG2", "IMPOWER", "IMPRODUCT", "IMREAL", "IMSIN", "IMSQRT", "IMSUB", "IMSUM", "INFO", "INTRATE",
        "ISO.CEILING", "ISPMT", "JIS", "KURT", "LEFTB", "LENB", "LINEST", "LOGEST", "LOGINV", "LOGNORMDIST", "MDURATION",
        "MIDB", "NEGBINOMDIST", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "PERCENTRANK", "PERMUT",
        "PHONETIC", "PRICE", "PRICEDISC", "PRICEMAT", "PROB", "RECEIVED", "REPLACEB", "RIGHTB", "RTD", "SEARCHB", "SKEW",
        "STANDARDIZE", "STEYX", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "TDIST", "TINV", "TREND", "TRIMMEAN", "TTEST",
        "VDB", "WEIBULL", "YIELD", "YIELDDISC", "YIELDMAT", "ZTEST",
    ];

    /// <summary>
    /// Future functions that <see cref="XLConstants.FutureFunctionMap"/> does not have.
    /// </summary>
    private static readonly string[] OtherFutureFunctions =
    [
        "ARRAYTOTEXT", "CALL", "CHOOSE", "COPILOT", "DATESTRING", "DAVERAGE", "DBCS", "DETECTLANGUAGE", "DGET",
        "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP", "ENCODEURL", "EUROCONVERT", "GROUPBY",
        "IMAGE", "ISTHAIDIGIT", "NUMBERSTRING", "PERCENTOF", "PIVOTBY", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST",
        "REGISTER.ID", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "STOCKHISTORY", "THAIDAYOFWEEK", "THAIDIGIT",
        "THAIMONTHOFYEAR", "THAINUMSOUND", "THAINUMSTRING", "THAISTRINGLENGTH", "THAIYEAR", "TRANSLATE", "TRIMRANGE",
        "USDOLLAR", "VALUETOTEXT",
    ];

    private static readonly Lazy<HashSet<string>> Names = new(() =>
    {
        var names = new HashSet<string>(XLCalcEngine.GetFunctionTable().Names, XLHelper.FunctionComparer);
        names.UnionWith(XLConstants.FutureFunctionMap.Value.Keys);
        names.UnionWith(MissingFunctions);
        names.UnionWith(OtherFutureFunctions);
        return names;
    });

    internal static bool IsFunction(string name) => Names.Value.Contains(name);
}
