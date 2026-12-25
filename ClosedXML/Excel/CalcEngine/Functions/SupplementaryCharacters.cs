using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// Creates the patterns for sets of characters above U+FFFF. A text has two UTF-16 units for each of them, so a class of
/// .NET can't contain them. A category, e.g. the letters, has hundreds of ranges above U+FFFF. So the pattern for a set is
/// correct only for the characters of one text. The other characters can be in the pattern or not.
/// </summary>
internal sealed class SupplementaryCharacters
{
    private const int FirstCharacter = 0x10000;
    private const int LastCharacter = 0x10FFFF;

    /// <summary>
    /// The number of characters with the same first UTF-16 unit.
    /// </summary>
    private const int BlockSize = 0x400;

    /// <summary>
    /// The different characters above U+FFFF of the text in ascending order.
    /// </summary>
    private readonly int[] _characters;

    private readonly Lazy<List<(int OtherCase, int Index)>> _casedLetters;
    private readonly Dictionary<int, List<(int First, int Last)>> _categoryRuns = [];
    private readonly Dictionary<(int Categories, bool IsNegated), string?> _categoryPatterns = [];

    internal SupplementaryCharacters(string text)
    {
        var characters = new List<int>();
        for (var i = 0; i < text.Length - 1; ++i)
        {
            if (char.IsSurrogatePair(text[i], text[i + 1]))
                characters.Add(char.ConvertToUtf32(text[i], text[++i]));
        }

        characters.Sort();
        _characters = characters.Distinct().ToArray();
        _casedLetters = new Lazy<List<(int OtherCase, int Index)>>(GetCasedLetters);
    }

    /// <summary>
    /// Have the two texts the same characters above U+FFFF?
    /// </summary>
    internal bool HasSameCharacters(SupplementaryCharacters other) => _characters.AsSpan().SequenceEqual(other._characters);

    /// <summary>
    /// Get the pattern for one character of a set.
    /// </summary>
    /// <param name="categories">The categories of the characters. See <see cref="PcreCharacterSet.Categories"/>.</param>
    /// <param name="ranges">
    /// The other characters, from <see cref="Merge"/>. The characters up to U+FFFF are not a part of the result.
    /// </param>
    /// <param name="ignoresCase">Add the other case of the letters in the <paramref name="ranges"/>?</param>
    /// <param name="isNegated">Get the pattern for one character above U+FFFF that is not in the set.</param>
    /// <returns><c>null</c> if no character of the text matches.</returns>
    internal string? GetPattern(int categories, List<(int First, int Last)> ranges, bool ignoresCase, bool isNegated)
    {
        if (ranges.Count > 0 && ranges[^1].Last >= FirstCharacter)
            return CreatePattern(Merge([.. GetRuns(categories), .. GetRuns(ranges, ignoresCase)]), isNegated);

        // A pattern can have many classes, so keep the results for the named sets.
        if (!_categoryPatterns.TryGetValue((categories, isNegated), out var pattern))
            _categoryPatterns.Add((categories, isNegated), pattern = CreatePattern(GetRuns(categories), isNegated));

        return pattern;
    }

    /// <summary>
    /// Get the pattern for a character above U+FFFF. It is correct for all texts.
    /// </summary>
    internal static string GetPattern(int character, bool ignoresCase)
    {
        var letter = new Rune(character);
        var (lower, upper) = ignoresCase ? (Rune.ToLowerInvariant(letter), Rune.ToUpperInvariant(letter)) : (letter, letter);
        return lower == upper ? GetUnits(letter) : $"{GetUnits(lower)}|{GetUnits(upper)}";

        static string GetUnits(Rune rune)
        {
            Span<char> units = stackalloc char[2];
            rune.EncodeToUtf16(units);
            return $@"\u{(int)units[0]:X4}\u{(int)units[1]:X4}";
        }
    }

    /// <summary>
    /// Get the positions of the characters with one of the categories.
    /// </summary>
    private List<(int First, int Last)> GetRuns(int categories)
    {
        if (!_categoryRuns.TryGetValue(categories, out var runs))
        {
            runs = [];
            for (var i = 0; i < _characters.Length; ++i)
            {
                if ((categories & (1 << (int)CharUnicodeInfo.GetUnicodeCategory(_characters[i]))) != 0)
                    runs.Add((i, i));
            }

            runs = Merge(runs);
            _categoryRuns.Add(categories, runs);
        }

        return runs;
    }

    /// <summary>
    /// Get the positions of the characters that are in one of the ranges.
    /// </summary>
    private List<(int First, int Last)> GetRuns(List<(int First, int Last)> ranges, bool ignoresCase)
    {
        var runs = new List<(int First, int Last)>();
        foreach (var (first, last) in ranges)
        {
            var (start, end) = (GetPosition(first), GetPosition(last + 1));
            if (start < end)
                runs.Add((start, end - 1));

            if (!ignoresCase)
                continue;

            var letters = _casedLetters.Value;
            var index = letters.BinarySearch((first, 0));
            for (index = index < 0 ? ~index : index; index < letters.Count && letters[index].OtherCase <= last; ++index)
                runs.Add((letters[index].Index, letters[index].Index));
        }

        return runs;

        // Get the position of the first character that is not before the limit.
        int GetPosition(int limit)
        {
            var position = System.Array.BinarySearch(_characters, limit);
            return position < 0 ? ~position : position;
        }
    }

    private List<(int OtherCase, int Index)> GetCasedLetters()
    {
        var letters = new List<(int OtherCase, int Index)>();
        for (var i = 0; i < _characters.Length; ++i)
        {
            var letter = new Rune(_characters[i]);
            foreach (var otherCase in new[] { Rune.ToLowerInvariant(letter), Rune.ToUpperInvariant(letter) })
            {
                if (otherCase != letter)
                    letters.Add((otherCase.Value, i));
            }
        }

        letters.Sort();
        return letters;
    }

    private string? CreatePattern(List<(int First, int Last)> runs, bool isNegated)
    {
        if (isNegated)
            runs = GetComplement(runs);

        if (runs.Count == 0)
            return null;

        // A range that starts and ends with a full block has a short pattern. So add the blocks without a different character.
        var ranges = new List<(int First, int Last)>();
        foreach (var (first, last) in runs)
        {
            var previous = first == 0 ? FirstCharacter - 1 : _characters[first - 1];
            var next = last == _characters.Length - 1 ? LastCharacter + 1 : _characters[last + 1];
            ranges.Add((Math.Min(_characters[first], (previous / BlockSize + 1) * BlockSize), Math.Max(_characters[last], next / BlockSize * BlockSize - 1)));
        }

        return GetPattern(ranges);
    }

    private List<(int First, int Last)> GetComplement(List<(int First, int Last)> runs)
    {
        var complement = new List<(int First, int Last)>();
        var start = 0;
        foreach (var (first, last) in runs)
        {
            if (first > start)
                complement.Add((start, first - 1));

            start = last + 1;
        }

        if (start < _characters.Length)
            complement.Add((start, _characters.Length - 1));

        return complement;
    }

    /// <summary>
    /// Get the pattern for one character of the ranges.
    /// </summary>
    private static string GetPattern(List<(int First, int Last)> ranges)
    {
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
}
