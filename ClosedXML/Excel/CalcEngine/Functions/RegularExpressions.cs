using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using static ClosedXML.Excel.CalcEngine.Functions.SignatureAdapter;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The functions that search for a regular expression in a text.
/// </summary>
internal static class RegularExpressions
{
    public static void Register(FunctionRegistry ce)
    {
        ce.RegisterFunction("REGEXEXTRACT", 2, 4, RegexExtract, FunctionFlags.Scalar | FunctionFlags.Future | FunctionFlags.ReturnsArray); // Returns the parts of a text that match a regular expression
        ce.RegisterFunction("REGEXREPLACE", 3, 5, RegexReplace, FunctionFlags.Scalar | FunctionFlags.Future); // Replaces the parts of a text that match a regular expression
        ce.RegisterFunction("REGEXTEST", 2, 3, RegexTest, FunctionFlags.Scalar | FunctionFlags.Future); // Checks if a part of a text matches a regular expression
    }

    /// <summary>
    /// Find the first item with a match of a regular expression, for the match mode 3 of XLOOKUP and XMATCH. A number, a
    /// logical value and a blank value are texts for the search. The case of the letters matters.
    /// </summary>
    /// <param name="ctx">The context of the formula.</param>
    /// <param name="target">The pattern. It is not an error.</param>
    /// <param name="items">The items in one column.</param>
    /// <param name="fromLast">Does the search start at the last item?</param>
    /// <param name="index">The 0-based index of the found item, or -1.</param>
    /// <returns>The error, if the pattern is not correct or if a match needs too much time.</returns>
    internal static XLError? FindItem(CalcContext ctx, ScalarValue target, Array items, bool fromLast, out int index)
    {
        index = -1;
        if (!target.ToText(ctx.Culture).TryPickT0(out var patternText, out var error))
            return error;

        if (!TryGetPattern(patternText, ignoresCase: false, out var pattern))
            return XLError.IncompatibleValue;

        // The items after the used height are blank, so one of them is enough.
        var usedHeight = items.UsedHeight;
        var hasBlankEnd = usedHeight < items.Height;
        var foundIndex = -1;
        var result = Search(() =>
        {
            if (hasBlankEnd && fromLast && IsMatch(ScalarValue.Blank))
            {
                foundIndex = items.Height - 1;
                return true;
            }

            for (var i = fromLast ? usedHeight - 1 : 0; fromLast ? i >= 0 : i < usedHeight; i += fromLast ? -1 : 1)
            {
                ctx.ThrowIfCancelled();
                if (IsMatch(items[i, 0]))
                {
                    foundIndex = i;
                    return true;
                }
            }

            if (hasBlankEnd && !fromLast && IsMatch(ScalarValue.Blank))
                foundIndex = usedHeight;

            return true;
        });

        index = foundIndex;
        return result.TryPickError(out error) ? error : null;

        bool IsMatch(ScalarValue item) => item.ToText(ctx.Culture).TryPickT0(out var text, out _) && pattern.GetMatches(ctx, text).Any();
    }

    private static AnyValue RegexTest(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetTexts(ctx, args[..2], out var texts, out var error) ||
            !TryGetPattern(ctx, args, texts[1], 2, out var pattern, out error))
            return error;

        return Search(() => AnyValue.From(pattern.GetMatches(ctx, texts[0]).Any()));
    }

    private static AnyValue RegexExtract(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetTexts(ctx, args[..2], out var texts, out var error) ||
            !DynamicArrays.TryGetNumber(args, 2, 0, ctx, out var mode, out error) ||
            !TryGetPattern(ctx, args, texts[1], 3, out var pattern, out error))
            return error;

        mode = Math.Truncate(mode);
        if (mode is < 0 or > 2)
            return XLError.IncompatibleValue;

        var text = texts[0];
        return Search(() =>
        {
            var results = new List<ScalarValue>();
            foreach (var match in pattern.GetMatches(ctx, text))
            {
                if (mode == 2)
                {
                    // Without a group, there is nothing to return.
                    if (pattern.GroupCount == 0)
                        return XLError.IncompatibleValue;

                    for (var i = 1; i <= pattern.GroupCount; ++i)
                        results.Add(match.Match.Groups[i].Value);

                    break;
                }

                results.Add(text[match.Start..match.End]);
                if (mode == 0)
                    return results[0].ToAnyValue();
            }

            if (results.Count == 0)
                return XLError.NoValueAvailable;

            return results.Count <= XLHelper.MaxColumnNumber
                ? new LiteralArray(1, results.Count, results)
                : XLError.NumberInvalid;
        });
    }

    private static AnyValue RegexReplace(CalcContext ctx, Span<AnyValue> args)
    {
        if (!TryGetTexts(ctx, args[..3], out var texts, out var error) ||
            !DynamicArrays.TryGetNumber(args, 3, 0, ctx, out var occurrence, out error) ||
            !TryGetPattern(ctx, args, texts[1], 4, out var pattern, out error))
            return error;

        occurrence = Math.Truncate(occurrence);
        return Search(() => Replace(ctx, texts[0], pattern, texts[2], occurrence));
    }

    /// <param name="ctx">The context of the formula.</param>
    /// <param name="text">The text.</param>
    /// <param name="pattern">The pattern.</param>
    /// <param name="replacementText">The text that replaces a match.</param>
    /// <param name="occurrence">
    /// The number of the only match that the function replaces. A negative number counts from the last match. Zero is for
    /// all matches.
    /// </param>
    private static AnyValue Replace(CalcContext ctx, string text, PcrePattern pattern, string replacementText, double occurrence)
    {
        var matches = pattern.GetMatches(ctx, text);
        if (occurrence < 0)
        {
            var allMatches = matches.ToList();
            matches = -occurrence <= allMatches.Count ? [allMatches[allMatches.Count + (int)occurrence]] : [];
        }
        else if (occurrence > 0)
        {
            matches = matches.Skip((int)Math.Min(occurrence - 1, int.MaxValue)).Take(1);
        }

        // Excel finds an error in the replacement text only if there is a match.
        PcreReplacement? replacement = null;
        var result = new StringBuilder();
        var end = 0;
        foreach (var match in matches)
        {
            replacement ??= PcreReplacement.Parse(replacementText, pattern);
            if (replacement is null)
            {
                // The calculation does not have all items of a replacement of Excel.
                CalculationRecorder.Current?.EngineDifference();
                return XLError.IncompatibleValue;
            }

            // The start of a match can be in the previous match, if the pattern has \K after a look at the text before.
            result.Append(text, end, Math.Max(match.Start - end, 0));
            if (!replacement.TryAppend(result, text, match))
                return XLError.IncompatibleValue;

            end = match.End;
        }

        if (replacement is null)
            return text;

        result.Append(text, end, text.Length - end);
        return result.Length <= XLHelper.CellTextLimit ? result.ToString() : XLError.IncompatibleValue;
    }

    /// <summary>
    /// Get the texts of the arguments. The first error is the result.
    /// </summary>
    private static bool TryGetTexts(CalcContext ctx, Span<AnyValue> args, out string[] texts, out XLError error)
    {
        error = default;
        texts = new string[args.Length];
        for (var i = 0; i < args.Length; ++i)
        {
            if (!ToText(args[i], ctx).TryPickT0(out var text, out error))
                return false;

            texts[i] = text;
        }

        return true;
    }

    /// <param name="ctx">The context of the formula.</param>
    /// <param name="args">The arguments of the function.</param>
    /// <param name="text">The text of the pattern.</param>
    /// <param name="caseIndex">The index of the argument for the case of the letters.</param>
    /// <param name="pattern">The pattern.</param>
    /// <param name="error">The error, if an argument is not correct.</param>
    private static bool TryGetPattern(CalcContext ctx, Span<AnyValue> args, string text, int caseIndex, out PcrePattern pattern, out XLError error)
    {
        pattern = null!;
        if (!DynamicArrays.TryGetNumber(args, caseIndex, 0, ctx, out var ignoresCase, out error))
            return false;

        ignoresCase = Math.Truncate(ignoresCase);
        error = XLError.IncompatibleValue;
        if (ignoresCase is not (0 or 1))
            return false;

        if (!TryGetPattern(text, ignoresCase == 1, out var result))
            return false;

        pattern = result;
        return true;
    }

    private static bool TryGetPattern(string text, bool ignoresCase, [NotNullWhen(true)] out PcrePattern? pattern)
    {
        if (PcrePattern.TryGet(text, ignoresCase, out pattern))
            return true;

        // .NET does not have all items of a pattern of Excel.
        CalculationRecorder.Current?.EngineDifference();
        return false;
    }

    /// <summary>
    /// Calculate the result of a search. A search that needs too much time or memory is <c>#VALUE!</c>, as in Excel.
    /// </summary>
    private static AnyValue Search(Func<AnyValue> search)
    {
        try
        {
            return search();
        }
        catch (Exception ex) when (ex is RegexMatchTimeoutException or NotSupportedException)
        {
            CalculationRecorder.Current?.EngineDifference();
            return XLError.IncompatibleValue;
        }
    }
}
