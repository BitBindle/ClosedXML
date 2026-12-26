using System;
using System.Text.RegularExpressions;

namespace ClosedXML.Excel.CalcEngine.Visitors;

/// <summary>
/// The operators <c>.:.</c>, <c>.:</c> and <c>:.</c> remove the blank rows and columns at the edges of a range. A file has a
/// function for each operator, e.g. <c>_xlfn._TRO_ALL(A1:A10)</c> for <c>A1.:.A10</c>. The parser does not know the operators.
/// </summary>
internal static partial class TrimmedRange
{
    internal const string All = "_TRO_ALL";
    internal const string Leading = "_TRO_LEADING";
    internal const string Trailing = "_TRO_TRAILING";

    /// <summary>
    /// The parts of a formula that are not a range of cells, but can have the text of one. They are a text, the name of a sheet
    /// and the brackets of a structured reference. A part without an end goes to the end of the formula. So the search reads
    /// each character only a few times.
    /// </summary>
    private const string OtherText = """
        "[^"]*"?
        |'(?>[^']|'')*'?!?
        |\[(?>[^\[\]']|'.|\[(?>[^\[\]']|'.)*\]?)*\]?
        """;

    private const string Sheet = @"(?<sheet>(?:'(?>(?:[^']|'')+)'|(?>\[[0-9]+\])?[\w.]+)!)?";

    private const string Start = @"(?<![\w.$\\?!'\]:])";

    internal static bool IsFunction(string name)
    {
        return XLHelper.FunctionComparer.Equals(name, All) || XLHelper.FunctionComparer.Equals(name, Leading) ||
               XLHelper.FunctionComparer.Equals(name, Trailing);
    }

    /// <summary>
    /// Replace each operator with its function (e.g. <c>SUM(A1.:.A10)</c> with <c>SUM(_xlfn._TRO_ALL(A1:A10))</c>).
    /// </summary>
    internal static string ReplaceOperators(string formula)
    {
        if (!formula.Contains(".:", StringComparison.Ordinal) && !formula.Contains(":.", StringComparison.Ordinal))
            return formula;

        return OperatorRegex().Replace(formula, static match =>
        {
            var first = match.Groups["first"].Value;
            var last = match.Groups["last"].Value;
            if (!match.Groups["operator"].Success || !IsRange(first, last))
                return match.Value;

            var function = match.Groups["operator"].Value switch
            {
                ".:." => All,
                ".:" => Leading,
                _ => Trailing,
            };
            return $"_xlfn.{function}({match.Groups["sheet"].Value}{first}:{last})";
        });
    }

    /// <summary>
    /// Replace each function with its operator in the text that a user sees. The function has no prefix in this text. Excel
    /// writes the function only for an operator, so another argument than a range keeps the function.
    /// </summary>
    internal static string RestoreOperators(string text)
    {
        if (!text.Contains("_TRO_", StringComparison.Ordinal))
            return text;

        return FunctionRegex().Replace(text, static match =>
        {
            var first = match.Groups["first"].Value;
            var last = match.Groups["last"].Value;
            if (!match.Groups["function"].Success || !IsRange(first, last))
                return match.Value;

            var rangeOperator = match.Groups["function"].Value switch
            {
                All => ".:.",
                Leading => ".:",
                _ => ":.",
            };
            return $"{match.Groups["sheet"].Value}{first}{rangeOperator}{last}";
        });
    }

    /// <summary>
    /// Are both texts cells, both columns or both rows?
    /// </summary>
    private static bool IsRange(string first, string last)
    {
        return (XLHelper.IsValidA1Address(first) && XLHelper.IsValidA1Address(last)) ||
               (XLHelper.IsValidColumn(first.Replace("$", string.Empty)) && XLHelper.IsValidColumn(last.Replace("$", string.Empty))) ||
               (XLHelper.IsValidRow(first.Replace("$", string.Empty)) && XLHelper.IsValidRow(last.Replace("$", string.Empty)));
    }

    // The first operator of A1:.A3:.A5 and of A1:.A3:B4:.C5 does not change, because the function of the second one needs two cells.
    [GeneratedRegex(
        Start + Sheet + @"(?<first>\$?[A-Za-z]{1,3}(?:\$?[0-9]{1,7})?|\$?[0-9]{1,7})(?<operator>\.:\.?|:\.)(?<last>\$?[A-Za-z]{1,3}(?:\$?[0-9]{1,7})?|\$?[0-9]{1,7})(?![\w.(!?$#\\]|(?::[A-Za-z0-9$]+)*(?:\.:|:\.))|" + OtherText,
        RegexOptions.IgnorePatternWhitespace | RegexOptions.CultureInvariant)]
    private static partial Regex OperatorRegex();

    [GeneratedRegex(
        Start + @"(?<function>_TRO_(?:ALL|LEADING|TRAILING))\(" + Sheet + @"(?<first>[A-Z0-9$]+):(?<last>[A-Z0-9$]+)\)|" + OtherText,
        RegexOptions.IgnorePatternWhitespace | RegexOptions.CultureInvariant)]
    private static partial Regex FunctionRegex();
}
