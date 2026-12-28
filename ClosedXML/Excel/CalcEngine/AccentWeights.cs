using System;
using System.Buffers;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// The order of the accents in Excel. The first letter with a different accent decides, e.g. <c>coté</c> is before <c>côte</c>.
/// </summary>
/// <remarks>
/// <para>Check workbooks with Excel for Windows have the order of these accents:</para>
/// <list type="number">
///   <item>acute, grave, dot above, circumflex, diaeresis</item>
///   <item>caron, breve, macron, tilde, ring</item>
///   <item>ogonek, cedilla, double acute, line of <c>ø</c></item>
///   <item>hook above, double grave, inverted breve, horn</item>
///   <item>line of <c>đ</c>, dot below, comma below</item>
/// </list>
/// <para>
/// A letter with two accents has the sum of their weights. The sums give the recorded order of the letters of Vietnamese, e.g.
/// <c>ổ ớ ờ ỡ ộ ở ợ</c>. The order of <c>ø</c> with the hook above and the order of <c>ł</c> are not recorded. All other accents have the same weight, so the
/// language decides. This weight is after all recorded accents.
/// </para>
/// </remarks>
internal static class AccentWeights
{
    /// <summary>
    /// The maximum number of letters that one character can have, e.g. <c>㎮</c>.
    /// </summary>
    private const int MaxLetters = 4;

    private const byte Other = 64;

    // The character has more than one letter, or it is not a letter.
    private const byte Unknown = byte.MaxValue;

    private const char FirstLetter = '\u00C0';
    private const char FirstGreekLetter = '\u0370';
    private const char FirstLetterOfSecondBlock = '\u1E00';

    // The Latin letters.
    private static readonly byte[] Letters = Create(FirstLetter, '\u02AF');
    private static readonly byte[] GreekAndCyrillicLetters = Create(FirstGreekLetter, '\u052F');
    private static readonly byte[] LettersOfSecondBlock = Create(FirstLetterOfSecondBlock, '\u1EFF');

    /// <summary>
    /// Can the text have an accent? The characters of East Asia have none.
    /// </summary>
    internal static bool CanHaveAccent(ReadOnlySpan<char> text)
    {
        return text.ContainsAnyInRange(FirstLetter, '\u2DFF') || text.ContainsAnyInRange('\uA640', '\uABFF') || text.ContainsAnyInRange('\uD800', '\uDFFF');
    }

    /// <summary>
    /// Compare the accents of two texts that have the same letters. The result is 0 if only the language can decide.
    /// </summary>
    /// <remarks>
    /// The languages can call two texts with different characters the same, e.g. <c>㎡é</c> and <c>m2é</c>. Such texts have the same
    /// weights. For this reason, the weights are those of the Latin, Greek and Cyrillic letters. All other characters have no weight. An
    /// accent after a letter of a different alphabet, a digit, a space or a symbol has no effect.
    /// </remarks>
    internal static int Compare(ReadOnlySpan<char> x, ReadOnlySpan<char> y)
    {
        byte[]? rented = null;
        var length = MaxLetters * (x.Length + y.Length);
        var buffer = length <= 512 ? stackalloc byte[length] : rented = ArrayPool<byte>.Shared.Rent(length);
        var weightsX = buffer[..(MaxLetters * x.Length)];
        var weightsY = buffer[weightsX.Length..];
        weightsX = weightsX[..WriteWeights(x, weightsX)];
        weightsY = weightsY[..WriteWeights(y, weightsY)];
        var result = weightsX.SequenceCompareTo(weightsY);
        if (rented is not null)
            ArrayPool<byte>.Shared.Return(rented);

        return result;
    }

    /// <summary>
    /// Write the sum of the weights of the accents for each letter up to the last letter with an accent.
    /// </summary>
    /// <returns>The number of the weights.</returns>
    private static int WriteWeights(ReadOnlySpan<char> text, Span<byte> weights)
    {
        var count = 0;
        var ignoresAccents = false;

        // One character has at most 18 parts.
        Span<char> parts = stackalloc char[18];
        while (!text.IsEmpty)
        {
            var c = text[0];
            var length = 1;
            if (!TryWrite(c, weights, ref count, ref ignoresAccents) && !HasNoLatinLetter(c) && Rune.DecodeFromUtf16(text, out var rune, out length) == OperationStatus.Done)
            {
                if (length > 1)
                    ignoresAccents |= CanHaveOwnAccent(Rune.GetUnicodeCategory(rune));

                // U+FFFE is not a character, and .NET refuses to normalize it.
                if (c != '\uFFFE' && text[..length].TryNormalize(parts, out var partCount, NormalizationForm.FormKD))
                {
                    foreach (var part in parts[..partCount])
                        TryWrite(part, weights, ref count, ref ignoresAccents);
                }
            }

            text = text[length..];
        }

        while (count > 0 && weights[count - 1] == 0)
            count--;

        return count;
    }

    /// <param name="c">The character.</param>
    /// <param name="weights">The weights of the letters.</param>
    /// <param name="count">The number of the letters.</param>
    /// <param name="ignoresAccents">Is an accent at this position not a part of a letter with a weight?</param>
    /// <returns>Is the character complete? If not, its parts can be letters or accents.</returns>
    private static bool TryWrite(char c, Span<byte> weights, ref int count, ref bool ignoresAccents)
    {
        var weight = char.IsAsciiLetter(c) ? (byte)0 : GetWeight(c);
        if (weight == Unknown)
        {
            // A symbol such as ´ has the parts space and accent.
            ignoresAccents |= CanHaveOwnAccent(char.GetUnicodeCategory(c));
            return char.IsAscii(c);
        }

        if (!IsAccent(c))
        {
            weights[count++] = weight;
            ignoresAccents = false;
        }
        else if (count > 0 && !ignoresAccents)
        {
            weights[count - 1] = (byte)Math.Min(weights[count - 1] + weight, Unknown);
        }

        return true;
    }

    // The languages ignore some characters of the other categories, e.g. U+200D. An accent after them is a part of the letter before them.
    private static bool CanHaveOwnAccent(UnicodeCategory category) => category
        is UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or UnicodeCategory.TitlecaseLetter or UnicodeCategory.OtherLetter
        or UnicodeCategory.DecimalDigitNumber or UnicodeCategory.LetterNumber or UnicodeCategory.OtherNumber
        or UnicodeCategory.SpaceSeparator
        or (>= UnicodeCategory.ConnectorPunctuation and <= UnicodeCategory.OtherSymbol);

    // The characters are kana, Chinese characters, Korean syllables or the characters for private use.
    private static bool HasNoLatinLetter(char c) => c is >= '\u3000' and <= '\u324F' or >= '\u3400' and <= '\uA63F' or >= '\uAC00' and <= '\uD7FF' or >= '\uE000' and <= '\uFAFF';

    // The last characters of the block are small letters above a letter. The languages compare them as letters.
    private static bool IsAccent(char c) => c is >= '\u0300' and <= '\u0362';

    private static byte GetWeight(char c) => c switch
    {
        >= FirstLetter and <= '\u02AF' => Letters[c - FirstLetter],
        >= FirstGreekLetter and <= '\u052F' => GreekAndCyrillicLetters[c - FirstGreekLetter],
        >= FirstLetterOfSecondBlock and <= '\u1EFF' => LettersOfSecondBlock[c - FirstLetterOfSecondBlock],
        >= '\u0363' and <= '\u036F' => 0,

        // The letters g, k, n, r and s with a line. Unicode has no parts for them.
        >= '\uA7A0' and <= '\uA7A9' => Other,
        _ => IsAccent(c) ? GetWeightOfAccent(c) : Unknown,
    };

    private static byte GetWeightOfAccent(char accent) => accent switch
    {
        '\u0301' or '\u0341' => 14,
        '\u0300' or '\u0340' => 15,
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
        '\u0309' => 35,
        '\u030F' => 36,
        '\u0311' => 37,
        '\u031B' => 42,
        '\u0335' => 48,
        '\u0323' => 52,
        '\u0326' => 54,
        '\u0344' => 14 + 19,

        // The languages ignore U+034F.
        '\u034F' => 0,
        _ => Other,
    };

    private static byte[] Create(char first, char last)
    {
        var weights = new byte[last - first + 1];
        for (var c = first; c <= last; ++c)
        {
            var weight = 0;
            var letters = 0;
            foreach (var part in c.ToString().Normalize(NormalizationForm.FormKD))
            {
                if (IsAccent(part))
                    weight += GetWeightOfAccent(part);
                else if (char.IsLetter(part))
                    letters++;

                // Unicode has no parts for these letters. They are variants of o, d, h and l.
                weight += char.ToLowerInvariant(part) switch
                {
                    'ø' => GetWeightOfAccent('\u0338'),
                    'đ' or 'ħ' or 'ł' => GetWeightOfAccent('\u0335'),
                    'ð' => Other,
                    _ => 0,
                };
            }

            weights[c - first] = letters == 1 ? (byte)weight : Unknown;
        }

        return weights;
    }
}
