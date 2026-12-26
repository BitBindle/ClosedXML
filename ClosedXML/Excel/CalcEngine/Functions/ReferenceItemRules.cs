namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that do not read the items of a <see cref="ReferencesArray"/> as <c>#VALUE!</c>.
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
            "DSUM", "DVAR", "DVARP", "FORMULATEXT", "INDEX", "ISEVEN", "ISFORMULA", "ISODD", "OFFSET", "PHONETIC", "RANK", "RANK.AVG",
            "RANK.EQ", "ROW");
        ce.ReadReferenceItemsFrom(3, ReferenceItems.EachInArrayFormula, "AGGREGATE");

        // The second group moves items. Excel keeps the references there, and most functions read their first cells later.
        ce.ReadReferenceItems(ReferenceItems.FirstCell,
            "AVEDEV", "AVERAGE", "AVERAGEA", "DEVSQ", "FREQUENCY", "GEOMEAN", "MAX", "MAXA", "MIN", "MINA", "MIRR", "NPV", "PRODUCT",
            "STDEV", "STDEV.P", "STDEV.S", "STDEVA", "STDEVP", "STDEVPA", "SUM", "SUMSQ", "VAR", "VAR.P", "VAR.S", "VARA", "VARP", "VARPA",
            "XIRR", "Z.TEST", "ZTEST");
        ce.ReadReferenceItems(ReferenceItems.FirstCell,
            "CHOOSECOLS", "CHOOSEROWS", "DROP", "EXPAND", "FILTER", "HSTACK", "SORT", "SORTBY", "TAKE", "TOCOL", "TOROW", "TRANSPOSE",
            "UNIQUE", "VSTACK", "WRAPCOLS", "WRAPROWS");
        ce.ReadReferenceItemsFrom(2, ReferenceItems.FirstCell, "LOOKUP");
        ce.ReadReferenceItemsFrom(2, ReferenceItems.FirstCell, "XLOOKUP");

        ce.ReadReferenceItems(ReferenceItems.Text,
            "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "SUMPRODUCT");
        ce.ReadReferenceItems(ReferenceItems.NumberError,
            "CHISQ.TEST", "CHITEST", "CORREL", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "F.TEST", "FORECAST", "FORECAST.LINEAR", "FTEST",
            "INTERCEPT", "PEARSON", "PROB", "RSQ", "SLOPE", "STEYX", "SUMX2MY2", "SUMX2PY2", "SUMXMY2");
        ce.ReadReferenceItems(ReferenceItems.NotAvailableError, "AND", "OR", "XOR");
    }
}
