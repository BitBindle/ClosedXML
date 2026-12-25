using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A set of characters above U+FFFF. A text has two UTF-16 units for each of them, so a class of .NET can't contain them.
/// </summary>
internal sealed class SupplementaryRanges
{
    private const int FirstCharacter = 0x10000;
    private const int LastCharacter = 0x10FFFF;

    /// <summary>
    /// The adjacent characters with the same category.
    /// </summary>
    private static readonly Lazy<List<(int First, int Last, UnicodeCategory Category)>> CategoryRanges = new(GetCategoryRanges);

    /// <summary>
    /// The letters that have a different form for the other case.
    /// </summary>
    private static readonly Lazy<List<(int Letter, int OtherCase)>> CasedLetters = new(GetCasedLetters);

    private readonly List<(int First, int Last)> _ranges = [];

    /// <summary>
    /// Add the characters of the categories. See <see cref="PcreCharacterSet.Categories"/>.
    /// </summary>
    internal void AddCategories(int categories)
    {
        if (categories == 0)
            return;

        foreach (var (first, last, category) in CategoryRanges.Value)
        {
            if ((categories & (1 << (int)category)) != 0)
                _ranges.Add((first, last));
        }
    }

    /// <summary>
    /// Add the characters of a range. The range can start before the first character of this set.
    /// </summary>
    internal void AddRange(int first, int last, bool ignoresCase)
    {
        first = Math.Max(first, FirstCharacter);
        if (last < first)
            return;

        _ranges.Add((first, last));
        if (!ignoresCase)
            return;

        foreach (var (letter, otherCase) in CasedLetters.Value)
        {
            if (first <= letter && letter <= last)
                _ranges.Add((otherCase, otherCase));
        }
    }

    /// <summary>
    /// Get the pattern for one character of the set.
    /// </summary>
    /// <param name="isNegated">Get the pattern for one character above U+FFFF that is not in the set.</param>
    /// <returns><c>null</c> if no character matches.</returns>
    internal string? GetPattern(bool isNegated)
    {
        var ranges = Merge();
        if (isNegated)
            ranges = GetComplement(ranges);

        if (ranges.Count == 0)
            return null;

        // The second units for each first unit. Many first units have the same second units.
        var secondUnits = new SortedDictionary<int, StringBuilder>();
        foreach (var (first, last) in ranges)
        {
            for (var start = first; start <= last; start = (start | 0x3FF) + 1)
            {
                var unit = start >> 10;
                if (!secondUnits.TryGetValue(unit, out var units))
                    secondUnits.Add(unit, units = new StringBuilder());

                units.Append(GetUnits(0xDC00 + (start & 0x3FF), 0xDC00 + (Math.Min(last, start | 0x3FF) & 0x3FF)));
            }
        }

        var alternatives = secondUnits
            .GroupBy(x => x.Value.ToString(), x => 0xD800 - (FirstCharacter >> 10) + x.Key, StringComparer.Ordinal)
            .Select(x => $"[{GetUnits(x)}][{x.Key}]")
            .ToList();

        // Most characters of a text are not a pair, so check the first unit before the alternatives.
        return alternatives.Count == 1 ? alternatives[0] : $@"(?=[\uD800-\uDBFF])(?:{string.Join('|', alternatives)})";
    }

    private static string GetUnits(IEnumerable<int> units)
    {
        var result = new StringBuilder();
        var (first, last) = (-1, -1);
        foreach (var unit in units)
        {
            if (unit != last + 1)
            {
                if (first >= 0)
                    result.Append(GetUnits(first, last));

                first = unit;
            }

            last = unit;
        }

        return result.Append(GetUnits(first, last)).ToString();
    }

    private static string GetUnits(int first, int last) => first == last ? $@"\u{first:X4}" : $@"\u{first:X4}-\u{last:X4}";

    private List<(int First, int Last)> Merge()
    {
        var merged = new List<(int First, int Last)>();
        foreach (var (first, last) in _ranges.Order())
        {
            if (merged.Count > 0 && first <= merged[^1].Last + 1)
                merged[^1] = (merged[^1].First, Math.Max(merged[^1].Last, last));
            else
                merged.Add((first, last));
        }

        return merged;
    }

    private static List<(int First, int Last)> GetComplement(List<(int First, int Last)> ranges)
    {
        var complement = new List<(int First, int Last)>();
        var start = FirstCharacter;
        foreach (var (first, last) in ranges)
        {
            if (first > start)
                complement.Add((start, first - 1));

            start = last + 1;
        }

        if (start <= LastCharacter)
            complement.Add((start, LastCharacter));

        return complement;
    }

    private static List<(int First, int Last, UnicodeCategory Category)> GetCategoryRanges()
    {
        var ranges = new List<(int First, int Last, UnicodeCategory Category)>();
        var start = FirstCharacter;
        var category = CharUnicodeInfo.GetUnicodeCategory(start);
        for (var c = start + 1; c <= LastCharacter; ++c)
        {
            var nextCategory = CharUnicodeInfo.GetUnicodeCategory(c);
            if (nextCategory == category)
                continue;

            ranges.Add((start, c - 1, category));
            (start, category) = (c, nextCategory);
        }

        ranges.Add((start, LastCharacter, category));
        return ranges;
    }

    private static List<(int Letter, int OtherCase)> GetCasedLetters()
    {
        var letters = new List<(int Letter, int OtherCase)>();
        foreach (var (first, last, category) in CategoryRanges.Value)
        {
            if (category is not (UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter))
                continue;

            for (var c = first; c <= last; ++c)
            {
                var letter = new Rune(c);
                var otherCase = category == UnicodeCategory.UppercaseLetter ? Rune.ToLowerInvariant(letter) : Rune.ToUpperInvariant(letter);
                if (otherCase != letter)
                    letters.Add((c, otherCase.Value));
            }
        }

        return letters;
    }
}
