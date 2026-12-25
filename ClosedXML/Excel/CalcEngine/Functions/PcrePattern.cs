using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Text.RegularExpressions;
using System.Threading;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A pattern of PCRE2 that .NET can search for.
/// </summary>
internal sealed class PcrePattern
{
    private const int MaxCachedPatterns = 100;
    private const int MaxExactPatterns = 10;

    /// <summary>
    /// The largest total length of the patterns of .NET in the cache.
    /// </summary>
    internal const int MaxCachedLength = 2_000_000;

    private const int MaxExactPatternLength = 50_000;

    /// <summary>
    /// The time limit for one match. A search in a text does not start another match after this time, so it needs at most
    /// two times this limit. Excel has a limit for the number of steps and gives <c>#VALUE!</c> after it.
    /// </summary>
    internal static readonly TimeSpan TimeLimit = TimeSpan.FromSeconds(1);

    /// <summary>
    /// A formula often uses one pattern for many cells. The value is <c>null</c> for a pattern that is not correct.
    /// </summary>
    private static readonly ConcurrentDictionary<(string Pattern, bool IgnoresCase), PcrePattern?> Cache = new();

    /// <summary>
    /// The total length of the patterns of .NET since the last clear of the cache. A replaced pattern also counts.
    /// </summary>
    private static long _cachedLength;

    private readonly string _pattern;
    private readonly RegexOptions _options;
    private readonly PcreTranslator.Result _translation;
    private readonly SearchPattern _search;

    /// <summary>
    /// The exact patterns for the last texts. The texts of a column often have different emoji, but the same pattern.
    /// </summary>
    private readonly ConcurrentDictionary<string, SearchPattern> _exactSearches = new(StringComparer.Ordinal);

    /// <summary>
    /// The exact pattern for the last text. Its length has no limit.
    /// </summary>
    private volatile Tuple<SupplementaryCharacters, SearchPattern>? _lastExactSearch;

    private PcrePattern(string pattern, bool ignoresCase)
    {
        _pattern = pattern;
        _options = RegexOptions.CultureInvariant | (ignoresCase ? RegexOptions.IgnoreCase : RegexOptions.None);
        _translation = PcreTranslator.Translate(pattern, ignoresCase);
        _search = CreateSearch(_translation.Pattern);
    }

    internal static long CachedLength => Interlocked.Read(ref _cachedLength);

    internal int GroupCount => _translation.GroupCount;

    /// <summary>
    /// The number of each group with a name.
    /// </summary>
    internal IReadOnlyDictionary<string, int> GroupNames => _translation.Names;

    /// <summary>
    /// Get a pattern.
    /// </summary>
    /// <returns><c>false</c> if the pattern is not correct, or if .NET has no equivalent for it.</returns>
    internal static bool TryGet(string pattern, bool ignoresCase, [NotNullWhen(true)] out PcrePattern? result)
    {
        var key = (pattern, ignoresCase);
        if (!Cache.TryGetValue(key, out result))
        {
            // The patterns can come from cells, so the cache needs a limit.
            if (Cache.Count >= MaxCachedPatterns)
                ClearCache();

            Cache[key] = result = Create(pattern, ignoresCase);
        }

        // The exact patterns for the texts also need memory.
        if (CachedLength > MaxCachedLength)
            ClearCache();

        return result is not null;
    }

    private static void ClearCache()
    {
        Cache.Clear();
        Interlocked.Exchange(ref _cachedLength, 0);
    }

    private static PcrePattern? Create(string pattern, bool ignoresCase)
    {
        try
        {
            return new PcrePattern(pattern, ignoresCase);
        }
        catch (Exception ex) when (ex is FormatException or NotSupportedException or ArgumentException)
        {
            return null;
        }
    }

    /// <summary>
    /// Get the matches of a text. An empty match can be next to a match, as in PCRE2.
    /// </summary>
    /// <exception cref="RegexMatchTimeoutException">The search needs too much time.</exception>
    /// <exception cref="NotSupportedException">The pattern for this text is too long, or .NET can't search for it.</exception>
    internal IEnumerable<PcreMatch> GetMatches(CalcContext ctx, string text)
    {
        var search = PcreTranslator.NeedsExactPattern(text) ? GetExactSearch(text) : _search;
        var end = Environment.TickCount64 + (long)TimeLimit.TotalMilliseconds;
        var position = 0;
        var isAfterEmptyMatch = false;
        while (position <= text.Length)
        {
            ctx.ThrowIfCancelled();
            if (Environment.TickCount64 > end)
                throw new RegexMatchTimeoutException(text, _pattern, TimeLimit);

            // After an empty match, PCRE2 looks for a match at the same position that is not empty.
            var match = GetMatch(isAfterEmptyMatch ? search.LongerRegex : search.Regex, text, position);
            if (match.Success)
            {
                var start = GetStart(match);
                yield return new PcreMatch(match, start);

                position = match.Index + match.Length;
                isAfterEmptyMatch = start == position;
                continue;
            }

            if (!isAfterEmptyMatch)
                yield break;

            isAfterEmptyMatch = false;
            position += position + 1 < text.Length && char.IsSurrogatePair(text, position) ? 2 : 1;
        }
    }

    private static Match GetMatch(Regex regex, string text, int position)
    {
        try
        {
            return regex.Match(text, position);
        }
        catch (IndexOutOfRangeException ex)
        {
            // The engine of .NET fails for a few patterns that repeat a group without characters.
            throw new NotSupportedException("The search for the pattern failed.", ex);
        }
    }

    private int GetStart(Match match)
    {
        if (!_translation.KeepsStart)
            return match.Index;

        var keep = match.Groups[GroupCount + 1];
        return keep.Success ? Math.Clamp(keep.Index, match.Index, match.Index + match.Length) : match.Index;
    }

    /// <summary>
    /// Get the pattern for a text that needs the exact pattern. A match can't start between the two units of a surrogate pair.
    /// </summary>
    private SearchPattern GetExactSearch(string text)
    {
        var characters = new SupplementaryCharacters(text);
        if (_lastExactSearch is { } last && last.Item1.HasSameCharacters(characters))
            return last.Item2;

        var translation = PcreTranslator.TranslateExactly(_pattern, _options.HasFlag(RegexOptions.IgnoreCase), _translation, characters);
        var pattern = $@"(?!(?<=[\uD800-\uDBFF])[\uDC00-\uDFFF])(?:{translation})";
        if (!_exactSearches.TryGetValue(pattern, out var search))
        {
            search = CreateSearch(pattern);
            if (_exactSearches.Count >= MaxExactPatterns)
                _exactSearches.Clear();

            if (pattern.Length <= MaxExactPatternLength)
                _exactSearches[pattern] = search;
        }

        _lastExactSearch = Tuple.Create(characters, search);
        return search;
    }

    private SearchPattern CreateSearch(string pattern)
    {
        Interlocked.Add(ref _cachedLength, pattern.Length);
        return new SearchPattern(pattern, _options);
    }

    /// <summary>
    /// The regular expressions of .NET for a translated pattern.
    /// </summary>
    private sealed class SearchPattern(string pattern, RegexOptions options)
    {
        /// <summary>
        /// The pattern of a match at the start position that does not end at the start position.
        /// </summary>
        private readonly Lazy<Regex> _longerRegex = new(() => new Regex($@"\G(?:{pattern})(?!\G)", options, TimeLimit));

        internal Regex Regex { get; } = new(pattern, options, TimeLimit);

        internal Regex LongerRegex => _longerRegex.Value;
    }
}

/// <summary>
/// A match of a <see cref="PcrePattern"/>.
/// </summary>
/// <param name="Match">The match of .NET.</param>
/// <param name="Start">The position of the first character. <c>\K</c> in a pattern changes it.</param>
internal readonly record struct PcreMatch(Match Match, int Start)
{
    internal int End => Match.Index + Match.Length;
}
