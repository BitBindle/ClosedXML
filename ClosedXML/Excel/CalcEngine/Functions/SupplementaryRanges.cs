using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// Creates the patterns for sets of characters above U+FFFF. A text has two UTF-16 units for each of them, so a class of
/// .NET can't contain them. A pattern can have many classes, so the object keeps the results for the named sets.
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

    private readonly Dictionary<int, List<(int First, int Last)>> _categoryRanges = [];
    private readonly Dictionary<(int Categories, bool IsNegated), string?> _categoryPatterns = [];

    /// <summary>
    /// Get the pattern for one character of a set.
    /// </summary>
    /// <param name="categories">The categories of the characters. See <see cref="PcreCharacterSet.Categories"/>.</param>
    /// <param name="ranges">
    /// The other characters, from <see cref="Merge"/>. The characters up to U+FFFF are not a part of the result.
    /// </param>
    /// <param name="ignoresCase">Add the other case of the letters in the <paramref name="ranges"/>?</param>
    /// <param name="isNegated">Get the pattern for one character above U+FFFF that is not in the set.</param>
    /// <returns><c>null</c> if no character matches.</returns>
    internal string? GetPattern(int categories, List<(int First, int Last)> ranges, bool ignoresCase, bool isNegated)
    {
        if (ranges.Count > 0 && ranges[^1].Last >= FirstCharacter)
            return CreatePattern(Merge([.. GetRanges(categories), .. GetCharacters(ranges, ignoresCase)]), isNegated);

        if (!_categoryPatterns.TryGetValue((categories, isNegated), out var pattern))
            _categoryPatterns.Add((categories, isNegated), pattern = CreatePattern(GetRanges(categories), isNegated));

        return pattern;
    }

    /// <summary>
    /// Get the merged ranges of the categories.
    /// </summary>
    private List<(int First, int Last)> GetRanges(int categories)
    {
        if (!_categoryRanges.TryGetValue(categories, out var ranges))
        {
            ranges = Merge(CategoryRanges.Value.Where(x => (categories & (1 << (int)x.Category)) != 0).Select(static x => (x.First, x.Last)).ToList());
            _categoryRanges.Add(categories, ranges);
        }

        return ranges;
    }

    private static List<(int First, int Last)> GetCharacters(List<(int First, int Last)> ranges, bool ignoresCase)
    {
        var characters = new List<(int First, int Last)>();
        foreach (var range in ranges)
        {
            if (range.Last < FirstCharacter)
                continue;

            var (first, last) = (Math.Max(range.First, FirstCharacter), range.Last);
            characters.Add((first, last));
            if (!ignoresCase)
                continue;

            var letters = CasedLetters.Value;
            var index = letters.BinarySearch((first, 0));
            for (index = index < 0 ? ~index : index; index < letters.Count && letters[index].Letter <= last; ++index)
                characters.Add((letters[index].OtherCase, letters[index].OtherCase));
        }

        return characters;
    }

    private static string? CreatePattern(List<(int First, int Last)> ranges, bool isNegated)
    {
        if (isNegated)
            ranges = GetComplement(ranges);

        if (ranges.Count == 0)
            return null;

        // The second units for each first unit. Many first units have the same second units.
        var secondUnits = new SortedDictionary<int, StringBuilder>();
        var allSecondUnits = new StringBuilder();
        foreach (var (first, last) in ranges)
        {
            for (var start = first; start <= last; start = (start | 0x3FF) + 1)
            {
                // A range can have all second units of many first units.
                var end = Math.Min(last, start | 0x3FF);
                if ((start & 0x3FF) == 0 && (last - start) >> 10 > 0)
                {
                    end = ((last + 1) & ~0x3FF) - 1;
                    allSecondUnits.Append(GetUnits(GetFirstUnit(start), GetFirstUnit(end)));
                    start = end;
                    continue;
                }

                if (!secondUnits.TryGetValue(GetFirstUnit(start), out var units))
                    secondUnits.Add(GetFirstUnit(start), units = new StringBuilder());

                units.Append(GetUnits(0xDC00 + (start & 0x3FF), 0xDC00 + (end & 0x3FF)));
            }
        }

        var alternatives = secondUnits
            .GroupBy(x => x.Value.ToString(), x => x.Key, StringComparer.Ordinal)
            .Select(x => $"[{GetUnits(x)}][{x.Key}]")
            .ToList();
        if (allSecondUnits.Length > 0)
            alternatives.Add($@"[{allSecondUnits}][\uDC00-\uDFFF]");

        // Most characters of a text are not a pair, so check the first unit before the alternatives.
        return alternatives.Count == 1 ? alternatives[0] : $@"(?=[\uD800-\uDBFF])(?:{string.Join('|', alternatives)})";
    }

    private static int GetFirstUnit(int character) => 0xD800 + ((character - FirstCharacter) >> 10);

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

    /// <summary>
    /// Sort the ranges and join the ranges that overlap or that are next to each other.
    /// </summary>
    internal static List<(int First, int Last)> Merge(List<(int First, int Last)> ranges)
    {
        ranges.Sort();
        var merged = new List<(int First, int Last)>();
        foreach (var (first, last) in ranges)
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
