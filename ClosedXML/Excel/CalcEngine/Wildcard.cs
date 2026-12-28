using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// A wildcard is at most 255 chars long text. It can contain <c>*</c> which indicates any number characters (including zero)
/// and <c>?</c> which indicates any single character. If you need to find <c>*</c> or <c>?</c> in a text, prefix them with
/// an escape character <c>~</c>.
/// </summary>
internal readonly struct Wildcard
{
    private readonly string _pattern;
    private readonly bool _unpairedTilda;

    public Wildcard(string pattern)
    {
        _pattern = pattern;
        var tildes = 0;
        while (tildes < _pattern.Length && _pattern[_pattern.Length - tildes - 1] == '~')
            tildes++;

        _unpairedTilda = tildes % 2 == 1;
    }

    /// <summary>
    /// Search for the wildcard anywhere in the text.
    /// </summary>
    /// <param name="input">Text used to search for a pattern.</param>
    /// <param name="culture">The culture of the upper case. In Turkish and Azerbaijani, <c>i</c> and <c>I</c> are different letters.</param>
    /// <returns>zero-based index of a first character in a text that matches to a pattern or -1, if match wasn't found.</returns>
    public int Search(ReadOnlySpan<char> input, CultureInfo? culture = null)
    {
        // Only the upper case of the letter i depends on the language.
        CalculationRecorder.Current?.LocaleIfBothHaveLetterI(_pattern, input);

        var pattern = _pattern.AsSpan();
        if (_pattern.Length > 255)
            return -1;

        if (_unpairedTilda)
            pattern = pattern[..^1];

        // The other cultures of .NET change ı to I, but Excel does not find it.
        var textInfo = (culture?.TwoLetterISOLanguageName is "tr" or "az" ? culture : CultureInfo.InvariantCulture).TextInfo;
        for (var i = 0; i <= input.Length; i++)
        {
            var (isMatch, _) = MatchFromStart(pattern, input[i..], textInfo, matchWholeInput: false);
            if (isMatch)
                return i;
        }

        return -1;
    }

    /// <summary>
    /// Match the pattern against input.
    /// </summary>
    /// <returns>Pattern matches whole input.</returns>
    public bool Matches(ReadOnlySpan<char> input)
    {
        // The match compares the upper case of the characters. Only the one of the letter i depends on the language.
        CalculationRecorder.Current?.LocaleIfBothHaveLetterI(_pattern, input);

        var pattern = _pattern.AsSpan();
        if (_pattern.Length > 255)
            return false;

        if (_unpairedTilda)
            pattern = pattern[..^1];

        var (isMatch, inputEndIndex) = MatchFromStart(pattern, input, CultureInfo.InvariantCulture.TextInfo, matchWholeInput: true);
        return isMatch && inputEndIndex == input.Length;
    }

    /// <summary>
    /// Does the start of an input match the pattern?
    /// </summary>
    /// <param name="pattern">The pattern.</param>
    /// <param name="input">The text to match.</param>
    /// <param name="textInfo">The rules for the upper case.</param>
    /// <param name="matchWholeInput">If <c>true</c>, a <c>*</c> takes more characters until the match ends at the end of
    ///   the input. If <c>false</c>, a match can end before the end of the input.</param>
    private static (bool IsMatch, int InputEndIndex) MatchFromStart(ReadOnlySpan<char> pattern, ReadOnlySpan<char> input, TextInfo textInfo, bool matchWholeInput)
    {
        var inputIndex = 0;
        var patternIndex = 0;
        var starIndex = -1; // Index of a last processed '*' in the pattern
        var matchIndex = 0; // Input index for last processed '*'. Basically a bookmark for backtracking.

        while (inputIndex < input.Length)
        {
            if (patternIndex < pattern.Length)
            {
                if (pattern[patternIndex] == '?')
                {
                    inputIndex++;
                    patternIndex++;
                    continue;
                }

                if (pattern[patternIndex] == '*')
                {
                    starIndex = patternIndex;
                    matchIndex = inputIndex;
                    patternIndex++;
                    continue;
                }

                if (pattern[patternIndex] == '~' && patternIndex + 1 < pattern.Length)
                    patternIndex++;

                if (textInfo.ToUpper(pattern[patternIndex]) == textInfo.ToUpper(input[inputIndex]))
                {
                    inputIndex++;
                    patternIndex++;
                    continue;
                }
            }
            else if (!matchWholeInput)
            {
                return (true, inputIndex);
            }

            // Pattern didn't match the input. If there was a previous '*', backtrack and try next position in input.
            if (starIndex != -1)
            {
                matchIndex++;
                inputIndex = matchIndex;
                patternIndex = starIndex + 1;
                continue;
            }

            // No match for pattern char or pattern is complete while input has characters left
            return (patternIndex == pattern.Length, inputIndex);
        }

        // The input has been fully matched. Check for remaining '*' in the pattern
        while (patternIndex < pattern.Length && pattern[patternIndex] == '*')
            patternIndex++;

        return (patternIndex == pattern.Length, inputIndex);
    }
}
