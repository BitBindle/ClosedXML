using System;
using System.Buffers;
using System.Text;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The order of the accents in Excel. The first letter with a different accent decides, e.g. <c>coté</c> is before <c>côte</c>.
/// </summary>
/// <remarks>
/// A check workbook with Excel for Windows has the order of these accents: acute, grave, dot above, circumflex, diaeresis, caron,
/// breve, macron, tilde, ring, ogonek, cedilla, double acute, and the line of <c>ø</c>. The order of all other accents is not
/// recorded. They have the same weight here, so the language decides.
/// </remarks>
internal static class AccentWeights
{
    private const int Other = 64;
    private const char FirstLetter = '\u00C0';
    private const char FirstLetterOfSecondBlock = '\u1E00';

    // The Latin letters with accents.
    private static readonly byte[] Letters = Create(FirstLetter, '\u024F');
    private static readonly byte[] LettersOfSecondBlock = Create(FirstLetterOfSecondBlock, '\u1EFF');

    private static readonly SearchValues<char> Accented = CreateAccented();

    /// <summary>
    /// Does the text have a Latin letter with an accent or an accent as a character?
    /// </summary>
    internal static bool HasAccent(ReadOnlySpan<char> text) => text.ContainsAny(Accented);

    /// <summary>
    /// Compare the accents of two texts that have the same letters. The result is 0 if only the language can decide.
    /// </summary>
    internal static int Compare(ReadOnlySpan<char> x, ReadOnlySpan<char> y)
    {
        while (!x.IsEmpty || !y.IsEmpty)
        {
            var result = ReadLetter(ref x).CompareTo(ReadLetter(ref y));
            if (result != 0)
                return result;
        }

        return 0;
    }

    /// <summary>
    /// Read one letter and the accents after it, and get the sum of the weights. An empty text has the weight 0.
    /// </summary>
    private static int ReadLetter(ref ReadOnlySpan<char> text)
    {
        var start = 0;
        while (start < text.Length && IsIgnored(text[start]))
            start++;

        if (start == text.Length)
        {
            text = default;
            return 0;
        }

        var weight = GetWeight(text[start]);
        var end = start + 1;
        for (; end < text.Length && (IsAccent(text[end]) || IsIgnored(text[end])); ++end)
            weight += GetWeight(text[end]);

        text = text[end..];
        return weight;
    }

    // The languages ignore these characters.
    private static bool IsIgnored(char c) => char.IsControl(c) || c is '\u200C' or '\u200D';

    private static bool IsAccent(char c) => c is >= '\u0300' and <= '\u036F';

    private static int GetWeight(char c)
    {
        if (c < FirstLetter)
            return 0;

        if (c - FirstLetter < Letters.Length)
            return Letters[c - FirstLetter];

        if (c >= FirstLetterOfSecondBlock && c - FirstLetterOfSecondBlock < LettersOfSecondBlock.Length)
            return LettersOfSecondBlock[c - FirstLetterOfSecondBlock];

        return IsAccent(c) ? GetWeightOfAccent(c) : 0;
    }

    private static int GetWeightOfAccent(char accent) => accent switch
    {
        '\u0301' => 14,
        '\u0300' => 15,
        '\u0307' => 16,
        '\u0302' => 18,
        '\u0308' => 19,
        '\u030C' => 20,
        '\u0306' => 21,
        '\u0304' => 23,
        '\u0303' => 25,
        '\u030A' => 26,
        '\u0328' => 27,
        '\u0327' => 28,
        '\u030B' => 29,
        '\u0338' => 33,
        _ => Other,
    };

    private static byte[] Create(char first, char last)
    {
        var weights = new byte[last - first + 1];
        for (var c = first; c <= last; ++c)
        {
            var weight = 0;
            foreach (var part in c.ToString().Normalize(NormalizationForm.FormD))
            {
                // Unicode has no parts for the line of this letter.
                if (part is 'ø' or 'Ø')
                    weight += GetWeightOfAccent('\u0338');
                else if (IsAccent(part))
                    weight += GetWeightOfAccent(part);
            }

            weights[c - first] = (byte)weight;
        }

        return weights;
    }

    private static SearchValues<char> CreateAccented()
    {
        var characters = new StringBuilder();
        for (var c = '\0'; c < char.MaxValue; ++c)
        {
            if (GetWeight(c) > 0)
                characters.Append(c);
        }

        return SearchValues.Create(characters.ToString());
    }
}
