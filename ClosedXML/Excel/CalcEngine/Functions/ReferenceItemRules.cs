using System;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that do not read the items of a <see cref="ReferencesArray"/> or the arrays of a <see cref="NestedArray"/> as
/// <c>#VALUE!</c>.
/// </summary>
internal static class ReferenceItemRules
{
    /// <summary>
    /// Set the rules of the registered functions.
    /// </summary>
    public static void Register(FunctionRegistry ce)
    {
        ce.ReadReferenceItems(ReferenceItems.Each,
            "AREAS", "AVERAGEIF", "AVERAGEIFS", "COUNTIF", "COUNTIFS", "MAXIFS", "MINIFS", "N", "SUBTOTAL", "SUMIF", "SUMIFS", "T");
        ce.ReadReferenceItems(ReferenceItems.EachInArrayFormula,
            "CELL", "COLUMN", "COUNTBLANK", "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP",
            "DSUM", "DVAR", "DVARP", "FORMULATEXT", "ISEVEN", "ISFORMULA", "ISODD", "OFFSET", "PHONETIC", "RANK", "RANK.AVG",
            "RANK.EQ", "ROW");
        ce.ReadReferenceItems("AGGREGATE", ReferenceItems.EachInArrayFormula, first: 3);

        ce.ReadReferenceItems(ReferenceItems.FirstCell,
            "AVEDEV", "AVERAGE", "AVERAGEA", "DEVSQ", "GEOMEAN", "MAX", "MAXA", "MIN", "MINA", "MIRR", "NPV", "PRODUCT",
            "STDEV", "STDEV.P", "STDEV.S", "STDEVA", "STDEVP", "STDEVPA", "SUM", "SUMSQ", "VAR", "VAR.P", "VAR.S", "VARA", "VARP", "VARPA",
            "Z.TEST", "ZTEST");
        ce.ReadReferenceItems("FREQUENCY", ReferenceItems.FirstCell, first: 0, last: 0);
        ce.ReadReferenceItems("GROUPBY", ReferenceItems.FirstCell, first: 1, last: 1);
        ce.ReadReferenceItems("PIVOTBY", ReferenceItems.FirstCell, first: 2, last: 2);
        ce.ReadReferenceItems("XLOOKUP", ReferenceItems.FirstCell, first: 3, last: 3);

        ce.ReadReferenceItems(ReferenceItems.OneCell, "XIRR");
        ce.ReadReferenceItems("GROWTH", ReferenceItems.OneCell, first: 3);
        ce.ReadReferenceItems("LINEST", ReferenceItems.OneCell, first: 2);
        ce.ReadReferenceItems("LOGEST", ReferenceItems.OneCell, first: 2);
        ce.ReadReferenceItems("TREND", ReferenceItems.OneCell, first: 3);

        ce.ReadReferenceItems(ReferenceItems.Text,
            "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "SUMPRODUCT");
        ReadOnlySpan<string> samples =
        [
            "CHISQ.TEST", "CHITEST", "CORREL", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "F.TEST", "FORECAST", "FORECAST.LINEAR", "FTEST",
            "INTERCEPT", "PEARSON", "PROB", "RSQ", "SLOPE", "STEYX", "SUMX2MY2", "SUMX2PY2", "SUMXMY2",
        ];
        ce.ReadReferenceItems(ReferenceItems.NumberError, samples);
        ce.ReadAllReferences(samples);

        // The type of the test decides how these functions read the second sample.
        ce.ReadReferenceItems("T.TEST", ReferenceItems.NumberError, first: 0, last: 0);
        ce.ReadReferenceItems("TTEST", ReferenceItems.NumberError, first: 0, last: 0);
        ce.ReadAllReferences("T.TEST", "TTEST", "UNIQUE");
        ce.IgnoreLastReferenceItems(
            "CORREL", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "FORECAST", "FORECAST.LINEAR", "INTERCEPT", "PEARSON", "RSQ", "SLOPE", "STEYX");
        ce.ReadReferenceItems(ReferenceItems.NotAvailableError, "AND", "OR", "XOR");

        ce.UseFirstValueOfGroup("IFERROR", "IFNA");
        ce.ReadNestedArrays(NestedArrayItems.AllValues, "COUNT", "COUNTA", "PERCENTOF", "SUM");
        ce.ReadNestedArrays(NestedArrayItems.NotAvailableError,
            "AVEDEV", "AVERAGE", "AVERAGEA", "DEVSQ", "FREQUENCY", "GEOMEAN", "HARMEAN", "KURT", "LARGE", "MAX", "MAXA", "MEDIAN", "MIN",
            "MINA", "MODE", "MODE.MULT", "MODE.SNGL", "NPV", "PERCENTILE", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK",
            "PERCENTRANK.EXC", "PERCENTRANK.INC", "PRODUCT", "QUARTILE", "QUARTILE.EXC", "QUARTILE.INC", "SKEW", "SKEW.P", "SMALL", "STDEV", "STDEV.P", "STDEV.S", "STDEVA", "STDEVP", "STDEVPA", "SUMSQ", "TRIMMEAN", "VAR",
            "VAR.P", "VAR.S", "VARA", "VARP", "VARPA", "Z.TEST", "ZTEST");
    }
}
