using System;
using System.Buffers;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Compares texts in the order of Excel. The language gives the order of the letters. These rules are the same in all
/// languages, and they do not depend on the library that .NET uses for the languages:
/// <list type="bullet">
///   <item>A hyphen and an apostrophe matter only if the texts are otherwise the same. The text without them is first.</item>
///   <item>The symbols have the order of Excel.</item>
///   <item>The letter <c>ß</c> is the same as <c>ss</c>. Other letters of this kind are, for example, <c>æ</c> and <c>œ</c>.</item>
/// </list>
/// </summary>
internal sealed class XLTextComparer : StringComparer
{
    /// <summary>
    /// The characters that matter only if the texts are otherwise the same: apostrophe, hyphen-minus, minus sign,
    /// hyphens and dashes. They have the order of Excel.
    /// </summary>
    private const string Marks = "'-\u2212\u2010\u2011\u2027\u2043\u2012\u2013\u2014\u2015";

    private const char SoftHyphen = '\u00AD';

    /// <summary>
    /// The spaces and the symbols in the order of Excel. A text that ends is before each of them, and a digit is after
    /// them.
    /// </summary>
    private const string Symbols =
        " \u205F\u202F\u3000\u00A0\t\n\v\f\r\u0085\u1680" +
        "\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A\u200B\u2028\u2029" +
        "!\"#$%&()*,./:;?@[\\]^_`{|}~¡¦¨¯´¸¿‘’‚“”„‹›¢£¤¥€+<=>±«»×÷§©¬®°µ¶·…†‡•‰";

    /// <summary>The subscript and the superscript digits. They are after the same digit in the normal position.</summary>
    private const string ScriptDigits =
        "\u2080\u2081\u2082\u2083\u2084\u2085\u2086\u2087\u2088\u2089" +
        "\u2070\u00B9\u00B2\u00B3\u2074\u2075\u2076\u2077\u2078\u2079";

    /// <summary>The characters that a comparison removes or replaces with two letters.</summary>
    private const string Replaced = Marks + "\u00ADßẞæÆœŒþÞﬀﬁﬂ";

    private static readonly SearchValues<char> SymbolValues = SearchValues.Create(Symbols);
    private static readonly SearchValues<char> ReplacedValues = SearchValues.Create(Replaced);

    // The language compares a text without these characters correctly. Without language data, a control character is before
    // the space, but all characters that are not symbols must be after the symbols.
    private static readonly SearchValues<char> SpecialValues = SearchValues.Create(
        Symbols[1..] + ScriptDigits + Replaced +
        "\0\u0001\u0002\u0003\u0004\u0005\u0006\u0007\u0008\u000E\u000F\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017" +
        "\u0018\u0019\u001A\u001B\u001C\u001D\u001E\u001F");

    // The search for these characters is faster than the search for the special characters. They have the order of their
    // character codes in English.
    private static readonly SearchValues<char> PlainValues =
        SearchValues.Create(" 0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz");

    private readonly CompareInfo _compareInfo;
    private readonly bool _ignoreCase;
    private readonly bool _isEnglish;

    /// <param name="culture">The language of the order.</param>
    /// <param name="ignoreCase">Are two texts that differ only in the case of the letters the same?</param>
    internal XLTextComparer(CultureInfo culture, bool ignoreCase = true)
    {
        _compareInfo = GetCompareInfo(culture);
        _ignoreCase = ignoreCase;
        _isEnglish = _compareInfo.Name.Split('-')[0] is "en" or "";
    }

    public override int Compare(string? x, string? y)
    {
        // A sort compares many texts, and this comparison is faster than the one of the language.
        if (_isEnglish && _ignoreCase && !x.AsSpan().ContainsAnyExcept(PlainValues) && !y.AsSpan().ContainsAnyExcept(PlainValues))
            return string.Compare(x, y, StringComparison.OrdinalIgnoreCase);

        return Compare(x, y, _compareInfo, _ignoreCase);
    }

    public override bool Equals(string? x, string? y) => Equals(x, y, _compareInfo, _ignoreCase);

    public override int GetHashCode(string obj)
    {
        char[]? rented = null;
        var length = 2 * obj.Length;
        var buffer = length <= 512 ? stackalloc char[length] : rented = ArrayPool<char>.Shared.Rent(length);
        var hashCode = _compareInfo.GetHashCode(Replace(obj, buffer, _compareInfo), _ignoreCase ? CompareOptions.IgnoreCase : CompareOptions.None);
        if (rented is not null)
            ArrayPool<char>.Shared.Return(rented);

        return hashCode;
    }

    /// <summary>
    /// Compare the order of two texts without case.
    /// </summary>
    internal static int Compare(string x, string y, CultureInfo culture) => Compare(x, y, GetCompareInfo(culture), ignoreCase: true);

    /// <summary>
    /// Are two texts the same without case?
    /// </summary>
    internal static bool Equals(string x, string y, CultureInfo culture) => Equals(x, y, GetCompareInfo(culture), ignoreCase: true);

    private static bool Equals(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareInfo compareInfo, bool ignoreCase)
    {
        if (x.SequenceEqual(y))
            return true;

        // Two different ASCII texts can only be the same without case. This check is much faster than a comparison. Hungarian
        // is the exception, because ccs is the same as cscs.
        if (!compareInfo.Name.StartsWith("hu", StringComparison.Ordinal) &&
            !x.Equals(y, StringComparison.OrdinalIgnoreCase) &&
            !x.ContainsAnyExceptInRange(' ', '~') && !y.ContainsAnyExceptInRange(' ', '~'))
            return false;

        return Compare(x, y, compareInfo, ignoreCase) == 0;
    }

    private static CompareInfo GetCompareInfo(CultureInfo culture)
    {
        // This language has the order of the character codes, so some letters are before the symbols.
        return culture.CompareInfo is { Name: "en-US-POSIX" } ? CultureInfo.InvariantCulture.CompareInfo : culture.CompareInfo;
    }

    /// <remarks>
    /// Each step compares the complete texts and decides only if the steps before it found no difference. All texts have the
    /// same steps, so the order of two texts always agrees with their order to a third text.
    /// </remarks>
    private static int Compare(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareInfo compareInfo, bool ignoreCase)
    {
        if (IsPlain(x) && IsPlain(y))
            return CompareLetters(x, y, compareInfo, ignoreCase);

        if (x.SequenceEqual(y))
            return 0;

        char[]? rented = null;
        var length = 2 * (x.Length + y.Length);
        var buffer = length <= 512 ? stackalloc char[length] : rented = ArrayPool<char>.Shared.Rent(length);
        var replacedX = Replace(x, buffer[..(2 * x.Length)], compareInfo);
        var replacedY = Replace(y, buffer[(2 * x.Length)..], compareInfo);

        var result = CompareWithoutAccents(replacedX, replacedY, compareInfo);
        if (result == 0)
            result = CompareLetters(replacedX, replacedY, compareInfo, ignoreCase);

        if (result == 0)
            result = ComparePositions(x, y, ScriptDigits);

        if (result == 0)
            result = ComparePositions(x, y, Marks);

        if (rented is not null)
            ArrayPool<char>.Shared.Return(rented);

        return result;
    }

    private static bool IsPlain(ReadOnlySpan<char> text) => !text.ContainsAnyExcept(PlainValues) || !text.ContainsAny(SpecialValues);

    /// <summary>
    /// Compare two texts in the order of the language. The case matters only if the texts are otherwise the same. With
    /// <see cref="CompareOptions.None"/>, .NET gives the letters of a different width another place, so it can't be the first step.
    /// </summary>
    private static int CompareLetters(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareInfo compareInfo, bool ignoreCase)
    {
        var result = compareInfo.Compare(x, y, CompareOptions.IgnoreCase);
        return result == 0 && !ignoreCase ? compareInfo.Compare(x, y, CompareOptions.None) : result;
    }

    /// <summary>
    /// Compare the parts between the symbols in the order of the language, and the symbols in the order of Excel. An
    /// accent matters only if the complete texts are otherwise the same, so it can't decide the order of a part.
    /// </summary>
    private static int CompareWithoutAccents(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareInfo compareInfo)
    {
        while (true)
        {
            var endX = x.IndexOfAny(SymbolValues);
            var endY = y.IndexOfAny(SymbolValues);
            var partX = endX < 0 ? x : x[..endX];
            var partY = endY < 0 ? y : y[..endY];
            if (!partX.SequenceEqual(partY))
            {
                var result = compareInfo.Compare(partX, partY, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace);
                if (result != 0)
                    return result;
            }

            if (endX < 0 || endY < 0)
                return endX.CompareTo(-1) - endY.CompareTo(-1);

            if (x[endX] != y[endY])
                return Symbols.IndexOf(x[endX]).CompareTo(Symbols.IndexOf(y[endY]));

            x = x[(endX + 1)..];
            y = y[(endY + 1)..];
        }
    }

    /// <summary>
    /// Compare the marks or the subscript and superscript digits of two texts that are otherwise the same. The first
    /// difference decides. A text without a further one of these characters is first, then a text with the character at a
    /// later position.
    /// </summary>
    /// <remarks>
    /// For some language libraries, such a digit is the same as the digit. A different character can also have a digit, for
    /// example <c>㎡</c>, so the comparison must not use the digits in the normal position.
    /// </remarks>
    private static int ComparePositions(ReadOnlySpan<char> x, ReadOnlySpan<char> y, string characters)
    {
        int positionX = 0, positionY = 0;
        while (true)
        {
            var indexX = ReadToNext(ref x, ref positionX, characters);
            var indexY = ReadToNext(ref y, ref positionY, characters);
            if (indexX >= 0 && indexY >= 0 && positionX != positionY)
                return positionY.CompareTo(positionX);

            if (indexX != indexY || indexX < 0)
                return indexX.CompareTo(indexY);
        }
    }

    /// <summary>
    /// Read the text to the end of the next one of the characters.
    /// </summary>
    /// <param name="text">The text, and then the text after the character.</param>
    /// <param name="position">The number of the letters before the character in the complete text.</param>
    /// <param name="characters">The characters to find.</param>
    /// <returns>The index in <paramref name="characters"/> or -1, if the text has no further one of them.</returns>
    private static int ReadToNext(ref ReadOnlySpan<char> text, ref int position, string characters)
    {
        for (var i = 0; i < text.Length; ++i)
        {
            var c = text[i];
            var index = characters.IndexOf(c);
            if (index >= 0)
            {
                text = text[(i + 1)..];
                return index;
            }

            // The texts can have different characters for the same letters, for example ß and ss.
            if (TryGetLetters(c, out _))
                position += 2;
            else if (c != SoftHyphen && !Marks.Contains(c) && char.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
                position++;
        }

        text = default;
        return -1;
    }

    /// <summary>
    /// Remove the marks and the soft hyphens, and write each letter such as <c>ß</c> as two letters.
    /// </summary>
    private static ReadOnlySpan<char> Replace(ReadOnlySpan<char> text, Span<char> buffer, CompareInfo compareInfo)
    {
        var index = text.IndexOfAny(ReplacedValues);
        if (index < 0)
            return text;

        var length = 0;
        while (index >= 0)
        {
            text[..index].CopyTo(buffer[length..]);
            length += index;
            var c = text[index];
            if (TryGetLetters(c, out var letters))
            {
                if (IsLetterOfAlphabet(c, compareInfo))
                {
                    buffer[length++] = c;
                }
                else
                {
                    letters.CopyTo(buffer[length..]);
                    length += letters.Length;
                }
            }

            text = text[(index + 1)..];
            index = text.IndexOfAny(ReplacedValues);
        }

        text.CopyTo(buffer[length..]);
        return buffer[..(length + text.Length)];
    }

    private static bool TryGetLetters(char c, [NotNullWhen(true)] out string? letters)
    {
        letters = c switch
        {
            'ß' => "ss",
            'ẞ' => "SS",
            'æ' => "ae",
            'Æ' => "AE",
            'œ' => "oe",
            'Œ' => "OE",
            'þ' => "th",
            'Þ' => "TH",
            'ﬀ' => "ff",
            'ﬁ' => "fi",
            'ﬂ' => "fl",
            _ => null,
        };
        return letters is not null;
    }

    /// <summary>
    /// Does the alphabet of the language have the letter? For example, <c>æ</c> is after <c>z</c> in Danish.
    /// </summary>
    private static bool IsLetterOfAlphabet(char c, CompareInfo compareInfo)
    {
        // Some language libraries sort þ after z in each language.
        if (c is 'þ' or 'Þ')
            return compareInfo.Name.Split('-')[0] is "is" or "fo";

        // Without language data, .NET compares the code of the characters. Then é is also after z.
        return c is 'æ' or 'Æ' or 'œ' or 'Œ' &&
            compareInfo.Compare([c], "z", CompareOptions.IgnoreCase) > 0 &&
            compareInfo.Compare("é", "z", CompareOptions.IgnoreCase) < 0;
    }
}
