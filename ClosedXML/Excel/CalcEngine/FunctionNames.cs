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
        "CUBEKPIMEMBER", "CUBEMEMBER", "CUBEMEMBERPROPERTY", "CUBERANKEDMEMBER", "CUBESET", "CUBESETCOUNT", "CUBEVALUE",
        "GETPIVOTDATA", "PHONETIC", "RTD",
    ];

    /// <summary>
    /// Future functions that <see cref="XLConstants.FutureFunctionMap"/> does not have.
    /// </summary>
    private static readonly string[] OtherFutureFunctions =
    [
        "CALL", "CHOOSE", "COPILOT", "DATESTRING", "DAVERAGE", "DETECTLANGUAGE", "DGET",
        "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP", "EUROCONVERT",
        "IMAGE", "ISTHAIDIGIT", "NUMBERSTRING",
        "REGISTER.ID", "ROUNDBAHTDOWN", "ROUNDBAHTUP", "STOCKHISTORY", "THAIDAYOFWEEK", "THAIDIGIT",
        "THAIMONTHOFYEAR", "THAINUMSOUND", "THAINUMSTRING", "THAISTRINGLENGTH", "THAIYEAR", "TRANSLATE",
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

    /// <summary>
    /// Does a call with this number of arguments miss an argument of a pair?
    /// </summary>
    internal static bool HasIncompletePair(string functionName, int argumentCount)
    {
        return functionName.ToUpperInvariant() switch
        {
            // Pairs of a condition and a value, or of a range and a criterion.
            "IFS" or "COUNTIFS" => argumentCount % 2 != 0,

            // Pairs of a name and a value, and then the result.
            "LET" => argumentCount % 2 == 0,

            // The range with the values, and then pairs of a range and a criterion.
            "SUMIFS" or "AVERAGEIFS" or "MAXIFS" or "MINIFS" => argumentCount % 2 == 0,
            _ => false
        };
    }
}
