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

    /// <summary>The digits. A digit of the second or the third line is after the same digit of the first line.</summary>
    private const string Digits =
        "0123456789" +
        "\u2080\u2081\u2082\u2083\u2084\u2085\u2086\u2087\u2088\u2089" +
        "\u2070\u00B9\u00B2\u00B3\u2074\u2075\u2076\u2077\u2078\u2079";

    /// <summary>The characters that a comparison removes or replaces with two letters.</summary>
    private const string Replaced = Marks + "\u00ADßẞæÆœŒþÞﬀﬁﬂ";

    private static readonly SearchValues<char> SymbolValues = SearchValues.Create(Symbols);
    private static readonly SearchValues<char> DigitValues = SearchValues.Create(Digits);
    private static readonly SearchValues<char> ReplacedValues = SearchValues.Create(Replaced);

    // The language compares a text without these characters correctly.
    private static readonly SearchValues<char> SpecialValues = SearchValues.Create(Symbols[1..] + Digits[10..] + Replaced);

    // The search for these characters is faster than the search for the special characters. They have the order of their
    // character codes in English.
    private static readonly SearchValues<char> PlainValues =
        SearchValues.Create(" 0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz");

    private readonly CompareInfo _compareInfo;
    private readonly CompareOptions _options;
    private readonly bool _isEnglish;

    /// <param name="culture">The language of the order.</param>
    /// <param name="ignoreCase">Are two texts that differ only in the case of the letters the same?</param>
    internal XLTextComparer(CultureInfo culture, bool ignoreCase = true)
    {
        _compareInfo = culture.CompareInfo;
        _options = ignoreCase ? CompareOptions.IgnoreCase : CompareOptions.None;
        _isEnglish = _compareInfo.Name.Split('-')[0] is "en" or "";
    }

    public override int Compare(string? x, string? y)
    {
        // A sort compares many texts, and this comparison is faster than the one of the language.
        if (_isEnglish && _options == CompareOptions.IgnoreCase && !x.AsSpan().ContainsAnyExcept(PlainValues) && !y.AsSpan().ContainsAnyExcept(PlainValues))
            return string.Compare(x, y, StringComparison.OrdinalIgnoreCase);

        return Compare(x, y, _compareInfo, _options);
    }

    public override bool Equals(string? x, string? y) => Equals(x, y, _compareInfo, _options);

    public override int GetHashCode(string obj)
    {
        char[]? rented = null;
        var length = 2 * obj.Length;
        var buffer = length <= 512 ? stackalloc char[length] : rented = ArrayPool<char>.Shared.Rent(length);
        var hashCode = _compareInfo.GetHashCode(Replace(obj, buffer, _compareInfo), _options);
        if (rented is not null)
            ArrayPool<char>.Shared.Return(rented);

        return hashCode;
    }

    /// <summary>
    /// Compare the order of two texts without case.
    /// </summary>
    internal static int Compare(string x, string y, CultureInfo culture) => Compare(x, y, culture.CompareInfo, CompareOptions.IgnoreCase);

    /// <summary>
    /// Are two texts the same without case?
    /// </summary>
    internal static bool Equals(string x, string y, CultureInfo culture) => Equals(x, y, culture.CompareInfo, CompareOptions.IgnoreCase);

    private static bool Equals(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareInfo compareInfo, CompareOptions options)
    {
        if (x.SequenceEqual(y))
            return true;

        // Two different ASCII texts can only be the same without case. This check is much faster than a comparison.
        if (!x.Equals(y, StringComparison.OrdinalIgnoreCase) &&
            !x.ContainsAnyExceptInRange(' ', '~') && !y.ContainsAnyExceptInRange(' ', '~'))
            return false;

        return Compare(x, y, compareInfo, options) == 0;
    }

    private static int Compare(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareInfo compareInfo, CompareOptions options)
    {
        if (IsPlain(x) && IsPlain(y))
            return compareInfo.Compare(x, y, options);

        if (x.SequenceEqual(y))
            return 0;

        char[]? rented = null;
        var length = 2 * (x.Length + y.Length);
        var buffer = length <= 512 ? stackalloc char[length] : rented = ArrayPool<char>.Shared.Rent(length);
        var replacedX = Replace(x, buffer[..(2 * x.Length)], compareInfo);
        var replacedY = Replace(y, buffer[(2 * x.Length)..], compareInfo);

        var result = CompareWithoutAccents(replacedX, replacedY, compareInfo);
        if (result == 0)
            result = compareInfo.Compare(replacedX, replacedY, options);

        if (result == 0)
            result = CompareDigits(replacedX, replacedY);

        if (result == 0)
            result = CompareMarks(x, y);

        if (rented is not null)
            ArrayPool<char>.Shared.Return(rented);

        return result;
    }

    private static bool IsPlain(ReadOnlySpan<char> text) => !text.ContainsAnyExcept(PlainValues) || !text.ContainsAny(SpecialValues);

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
    /// Compare the digits of two texts that are otherwise the same. For some language libraries, a superscript digit is
    /// the same as the digit.
    /// </summary>
    private static int CompareDigits(ReadOnlySpan<char> x, ReadOnlySpan<char> y)
    {
        while (true)
        {
            var indexX = x.IndexOfAny(DigitValues);
            var indexY = y.IndexOfAny(DigitValues);
            if (indexX < 0 || indexY < 0)
                return 0;

            if (x[indexX] != y[indexY])
                return Digits.IndexOf(x[indexX]).CompareTo(Digits.IndexOf(y[indexY]));

            x = x[(indexX + 1)..];
            y = y[(indexY + 1)..];
        }
    }

    /// <summary>
    /// Compare the hyphens and the apostrophes of two texts that are otherwise the same. The first difference decides:
    /// a text without a further mark is first, then a text with the mark at a later position.
    /// </summary>
    private static int CompareMarks(ReadOnlySpan<char> x, ReadOnlySpan<char> y)
    {
        int positionX = 0, positionY = 0;
        while (true)
        {
            var markX = ReadMark(ref x, ref positionX);
            var markY = ReadMark(ref y, ref positionY);
            if (markX >= 0 && markY >= 0 && positionX != positionY)
                return positionY.CompareTo(positionX);

            if (markX != markY || markX < 0)
                return markX.CompareTo(markY);
        }
    }

    /// <summary>
    /// Read the text to the end of the next mark.
    /// </summary>
    /// <param name="text">The text, and then the text after the mark.</param>
    /// <param name="position">The number of the letters before the mark in the complete text.</param>
    /// <returns>The index in <see cref="Marks"/> or -1, if the text has no further mark.</returns>
    private static int ReadMark(ref ReadOnlySpan<char> text, ref int position)
    {
        for (var i = 0; i < text.Length; ++i)
        {
            var c = text[i];
            var mark = Marks.IndexOf(c);
            if (mark >= 0)
            {
                text = text[(i + 1)..];
                return mark;
            }

            // The texts can have different characters for the same letters, for example ß and ss.
            if (TryGetLetters(c, out _))
                position += 2;
            else if (c != SoftHyphen && char.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark)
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
