using System;
using System.Buffers;
using System.Collections.Concurrent;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Compares texts in the order of Excel. The language gives the order of the letters. If a rule names no exception, it is
/// the same in all languages. The rules do not depend on the library that .NET uses for the languages:
/// <list type="bullet">
///   <item>A hyphen and an apostrophe matter only if the texts are otherwise the same. The text without them is first.</item>
///   <item>The symbols have the order of Excel.</item>
///   <item>The accents have the order of Excel. See <see cref="AccentWeights"/>. In some languages, the language gives their order.</item>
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

    /// <summary>
    /// The spaces and the symbols in the order of Excel. A text that ends is before each of them, and a digit is after
    /// them.
    /// </summary>
    private const string Symbols =
        " \u205F\u202F\u3000\u00A0\t\n\v\f\r\u0085\u1680" +
        "\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200A\u200B\u2028\u2029" +
        "!\"#$%&()*,./:;?@[\\]^_`{|}~¡¦¨¯´¸¿‘’‚“”„‹›¢£¤¥€+<=>±«»×÷§©¬®°µ¶·…†‡•‰";

    /// <summary>The subscript and the superscript digits. They are after the same digit in the normal position.</summary>
    private const string ScriptDigits =
        "\u2080\u2081\u2082\u2083\u2084\u2085\u2086\u2087\u2088\u2089" +
        "\u2070\u00B9\u00B2\u00B3\u2074\u2075\u2076\u2077\u2078\u2079";

    /// <summary>
    /// The characters that Unicode defines as the same as other characters of this class, for example <c>≠</c> as <c>=</c> with
    /// an accent. <see cref="TryDecompose"/> has the other characters.
    /// </summary>
    private const string Composed = "\u01E2\u01E3\u01FC\u01FD\u037E\u0385\u0387\u1FC1\u1FED\u1FEE\u1FEF\u1FFD\u2000\u2001\u2260\u226E\u226F";

    /// <summary>The characters that a comparison removes or replaces with other characters.</summary>
    private const string Replaced = Marks + "\u00ADßẞæÆœŒþÞﬀﬁﬂ" + Composed;

    /// <summary>The largest number of characters that replace one character, for example two letters and an accent.</summary>
    private const int MaxReplacement = 3;

    private const string Letters = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz";

    private static readonly SearchValues<char> SymbolValues = SearchValues.Create(Symbols);
    private static readonly SearchValues<char> ReplacedValues = SearchValues.Create(Replaced);

    // The language gives a text without these characters the same order as the steps of this class. This is not true for a
    // space. Thai ignores it, and some Arabic characters are the same as words with spaces. Without language data, a control
    // character is before the space, but all characters that are not symbols must be after the symbols.
    private static readonly SearchValues<char> SpecialValues = SearchValues.Create(
        Symbols + ScriptDigits + Replaced +
        "\0\u0001\u0002\u0003\u0004\u0005\u0006\u0007\u0008\u000E\u000F\u0010\u0011\u0012\u0013\u0014\u0015\u0016\u0017" +
        "\u0018\u0019\u001A\u001B\u001C\u001D\u001E\u001F");

    // The search for these characters is faster than the search for the special characters.
    private static readonly SearchValues<char> LetterValues = SearchValues.Create(Letters);

    // These characters have the order of their character codes in English.
    private static readonly SearchValues<char> EnglishValues = SearchValues.Create(" " + Letters);

    private static readonly ConcurrentDictionary<(CompareInfo CompareInfo, bool IgnoreCase), XLTextComparer> Comparers = new();

    private readonly CompareInfo _compareInfo;
    private readonly bool _ignoreCase;
    private readonly bool _isEnglish;
    private readonly bool _isHungarian;
    private readonly bool _ignoresSpaces;
    private readonly bool _hasAe;
    private readonly bool _hasOe;
    private readonly bool _hasThorn;
    private readonly bool _hasOwnAccents;

    private XLTextComparer(CompareInfo compareInfo, bool ignoreCase)
    {
        // The language en-US-POSIX has the order of the character codes, so some letters are before the symbols.
        _compareInfo = compareInfo.Name == "en-US-POSIX" ? CultureInfo.InvariantCulture.CompareInfo : compareInfo;
        _ignoreCase = ignoreCase;
        var language = _compareInfo.Name.Split('-')[0];
        _isEnglish = language is "en" or "";
        _isHungarian = language is "hu";
        _ignoresSpaces = _compareInfo.Compare("a b", "ab", CompareOptions.IgnoreCase) == 0;
        _hasAe = IsAfterZ("æ");
        _hasOe = IsAfterZ("œ");

        // Some language libraries sort þ after z in each language.
        _hasThorn = language is "is" or "fo";

        _hasOwnAccents =
            // The accents of Vietnamese are tones with a different order.
            language is "vi" ||

            // In Hungarian, ccs is the same as cscs, so the letters have no fixed position.
            _isHungarian ||

            // In Turkish, İ is the capital letter of i.
            _compareInfo.Compare("\u0130", "i", CompareOptions.IgnoreCase) == 0 ||

            // In Romanian, ş is the same as ș.
            _compareInfo.Compare("\u015F", "\u0219", CompareOptions.IgnoreCase) == 0 ||

            // In Lithuanian, an i with a dot and an acute is the same as í.
            _compareInfo.Compare("i\u0307\u0301", "\u00ED", CompareOptions.IgnoreCase) == 0 ||

            // In Canadian French, the last different accent decides.
            _compareInfo.Compare("cot\u00E9", "c\u00F4te", CompareOptions.IgnoreCase) > 0 ||

            // In the Nordic languages, letters without the same accents are variants of one letter of the alphabet, e.g. ä and æ.
            _compareInfo.Compare("\u00E4", "\u00E6", CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace) == 0;

        // Without language data, .NET compares the code of the characters. Then é is also after z.
        bool IsAfterZ(string letter) =>
            _compareInfo.Compare(letter, "z", CompareOptions.IgnoreCase) > 0 && _compareInfo.Compare("é", "z", CompareOptions.IgnoreCase) < 0;
    }

    /// <summary>
    /// Get the comparer of a language. The creation needs some comparisons, so each language has only one comparer.
    /// </summary>
    /// <param name="culture">The language of the order.</param>
    /// <param name="ignoreCase">Are two texts that differ only in the case of the letters the same?</param>
    internal static XLTextComparer Get(CultureInfo culture, bool ignoreCase = true)
    {
        return Comparers.GetOrAdd((culture.CompareInfo, ignoreCase), static key => new XLTextComparer(key.CompareInfo, key.IgnoreCase));
    }

    /// <summary>
    /// Compare the order of two texts without case.
    /// </summary>
    internal static int Compare(string x, string y, CultureInfo culture) => Get(culture).Compare(x, y);

    /// <summary>
    /// Are two texts the same without case?
    /// </summary>
    internal static bool Equals(string x, string y, CultureInfo culture) => Get(culture).Equals(x, y);

    public override int Compare(string? x, string? y)
    {
        // A sort compares many texts, and this comparison is faster than the one of the language.
        if (_isEnglish && _ignoreCase && !x.AsSpan().ContainsAnyExcept(EnglishValues) && !y.AsSpan().ContainsAnyExcept(EnglishValues))
            return string.Compare(x, y, StringComparison.OrdinalIgnoreCase);

        return Compare(x.AsSpan(), y.AsSpan());
    }

    public override bool Equals(string? x, string? y)
    {
        if (string.Equals(x, y))
            return true;

        // Two different ASCII texts can only be the same without case. This check is much faster than a comparison. Hungarian
        // is the exception, because ccs is the same as cscs.
        if (!_isHungarian &&
            !string.Equals(x, y, StringComparison.OrdinalIgnoreCase) &&
            !x.AsSpan().ContainsAnyExceptInRange(' ', '~') && !y.AsSpan().ContainsAnyExceptInRange(' ', '~'))
            return false;

        return Compare(x.AsSpan(), y.AsSpan()) == 0;
    }

    public override int GetHashCode(string obj)
    {
        char[]? rented = null;
        var length = MaxReplacement * obj.Length;
        var buffer = length <= 512 ? stackalloc char[length] : rented = ArrayPool<char>.Shared.Rent(length);
        var hashCode = _compareInfo.GetHashCode(Replace(obj, buffer), _ignoreCase ? CompareOptions.IgnoreCase : CompareOptions.None);
        if (rented is not null)
            ArrayPool<char>.Shared.Return(rented);

        return hashCode;
    }

    /// <remarks>
    /// Each step compares the complete texts and decides only if the steps before it found no difference. All texts have the
    /// same steps, so the order of two texts always agrees with their order to a third text.
    /// </remarks>
    private int Compare(ReadOnlySpan<char> x, ReadOnlySpan<char> y)
    {
        if (IsPlain(x) && IsPlain(y))
            return CompareLettersAndAccents(x, y, haveSameLetters: false);

        if (x.SequenceEqual(y))
            return 0;

        char[]? rented = null;
        var length = MaxReplacement * (x.Length + y.Length);
        var buffer = length <= 512 ? stackalloc char[length] : rented = ArrayPool<char>.Shared.Rent(length);
        var replacedX = Replace(x, buffer[..(MaxReplacement * x.Length)]);
        var replacedY = Replace(y, buffer[(MaxReplacement * x.Length)..]);

        var result = CompareParts(replacedX, replacedY, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace);
        if (result == 0)
            result = CompareLettersAndAccents(replacedX, replacedY, haveSameLetters: true);

        if (result == 0)
            result = ComparePositions(x, y, ScriptDigits);

        if (result == 0)
            result = ComparePositions(x, y, Marks);

        if (rented is not null)
            ArrayPool<char>.Shared.Return(rented);

        return result;
    }

    private static bool IsPlain(ReadOnlySpan<char> text) => !text.ContainsAnyExcept(LetterValues) || !text.ContainsAny(SpecialValues);

    /// <summary>
    /// Compare two texts in the order of the language, but with the accents in the order of Excel. The accents matter only if the
    /// letters are the same.
    /// </summary>
    /// <remarks>
    /// The language can call two texts with different weights the same, because a few rare characters are the same as two letters.
    /// The weights also decide then. If not, a third text can be between the two texts.
    /// </remarks>
    private int CompareLettersAndAccents(ReadOnlySpan<char> x, ReadOnlySpan<char> y, bool haveSameLetters)
    {
        var result = CompareLetters(x, y);
        if (_hasOwnAccents || (!AccentWeights.CanHaveAccent(x) && !AccentWeights.CanHaveAccent(y)) || x.SequenceEqual(y))
            return result;

        if (!haveSameLetters && result != 0 && CompareParts(x, y, CompareOptions.IgnoreCase | CompareOptions.IgnoreNonSpace) != 0)
            return result;

        var accents = AccentWeights.Compare(x, y);
        return accents == 0 ? result : accents;
    }

    /// <summary>
    /// Compare two texts in the order of the language. The case matters only if the texts are otherwise the same. With
    /// <see cref="CompareOptions.None"/>, .NET gives the letters of a different width another place, so it can't be the first step.
    /// </summary>
    private int CompareLetters(ReadOnlySpan<char> x, ReadOnlySpan<char> y)
    {
        var result = CompareComplete(x, y, CompareOptions.IgnoreCase);
        return result == 0 && !_ignoreCase ? CompareComplete(x, y, CompareOptions.None) : result;
    }

    private int CompareComplete(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareOptions options)
    {
        // If a language ignores the spaces, the library gives no consistent order for an accent after a space.
        return _ignoresSpaces ? CompareParts(x, y, options) : _compareInfo.Compare(x, y, options);
    }

    /// <summary>
    /// Compare the parts between the symbols in the order of the language, and the symbols in the order of Excel. An
    /// accent matters only if the complete texts are otherwise the same. So the first comparison of the parts must ignore it.
    /// </summary>
    private int CompareParts(ReadOnlySpan<char> x, ReadOnlySpan<char> y, CompareOptions options)
    {
        while (true)
        {
            var endX = x.IndexOfAny(SymbolValues);
            var endY = y.IndexOfAny(SymbolValues);
            var partX = endX < 0 ? x : x[..endX];
            var partY = endY < 0 ? y : y[..endY];
            if (!partX.SequenceEqual(partY))
            {
                var result = _compareInfo.Compare(partX, partY, options);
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
        if (x.IndexOfAny(characters) < 0 && y.IndexOfAny(characters) < 0)
            return 0;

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
        var rest = text;
        while (!rest.IsEmpty)
        {
            var c = rest[0];
            var index = characters.IndexOf(c);
            if (index >= 0)
            {
                text = rest[1..];
                return index;
            }

            var length = 1;
            if (char.IsAsciiLetterOrDigit(c))
                position++;
            else if (TryGetLetters(c, out var letters))
                position += letters.Length;
            else if (!Marks.Contains(c))
                position += CountLetters(rest, out length);

            rest = rest[length..];
        }

        text = default;
        return -1;
    }

    /// <summary>
    /// Count the letters of the first character. The texts can have different characters for the same letters, for example
    /// a Korean syllable and its parts, or <c>㎡</c> and <c>m2</c>. The characters that the languages ignore do not count:
    /// accents, characters without a glyph and the Arabic line that makes a word longer.
    /// </summary>
    private static int CountLetters(ReadOnlySpan<char> text, out int length)
    {
        // .NET refuses to normalize a half of a surrogate pair, and U+FFFE, which is not a character.
        if (Rune.DecodeFromUtf16(text, out var rune, out length) != OperationStatus.Done ||
            Rune.GetUnicodeCategory(rune) == UnicodeCategory.OtherNotAssigned)
            return 1;

        var count = 0;
        Span<char> parts = stackalloc char[CharacterParts.MaxLength];
        foreach (var part in parts[..CharacterParts.Write(rune, parts)].EnumerateRunes())
        {
            if (part.IsBmp && TryGetLetters((char)part.Value, out var letters))
                count += letters.Length;
            else if (part.Value != 0x0640 && Rune.GetUnicodeCategory(part) is not (UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or
                UnicodeCategory.EnclosingMark or UnicodeCategory.Format or UnicodeCategory.Control))
                count++;
        }

        return count;
    }

    /// <summary>
    /// Remove the marks and the soft hyphens, and write each letter such as <c>ß</c> as two letters. Characters that Unicode
    /// defines as the same get the same text.
    /// </summary>
    private ReadOnlySpan<char> Replace(ReadOnlySpan<char> text, Span<char> buffer)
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
            char? accent = null;
            if (TryDecompose(c, out var decomposition))
                (c, accent) = decomposition;

            if (TryGetLetters(c, out var letters))
            {
                if (IsLetterOfAlphabet(c))
                {
                    buffer[length++] = c;
                }
                else
                {
                    letters.CopyTo(buffer[length..]);
                    length += letters.Length;
                }
            }
            else if (SymbolValues.Contains(c))
            {
                buffer[length++] = c;
            }

            if (accent is not null)
                buffer[length++] = accent.Value;

            text = text[(index + 1)..];
            index = text.IndexOfAny(ReplacedValues);
        }

        text.CopyTo(buffer[length..]);
        return buffer[..(length + text.Length)];
    }

    private static bool TryDecompose(char c, out (char Character, char? Accent) decomposition)
    {
        decomposition = c switch
        {
            '\u01E2' => ('Æ', '\u0304'),
            '\u01E3' => ('æ', '\u0304'),
            '\u01FC' => ('Æ', '\u0301'),
            '\u01FD' => ('æ', '\u0301'),
            '\u037E' => (';', null),
            '\u0385' or '\u1FEE' => ('\u00A8', '\u0301'),
            '\u0387' => ('\u00B7', null),
            '\u1FC1' => ('\u00A8', '\u0342'),
            '\u1FED' => ('\u00A8', '\u0300'),
            '\u1FEF' => ('`', null),
            '\u1FFD' => ('\u00B4', null),
            '\u2000' => ('\u2002', null),
            '\u2001' => ('\u2003', null),
            '\u2260' => ('=', '\u0338'),
            '\u226E' => ('<', '\u0338'),
            '\u226F' => ('>', '\u0338'),
            _ => default,
        };
        return decomposition != default;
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
    private bool IsLetterOfAlphabet(char c) => c switch
    {
        'æ' or 'Æ' => _hasAe,
        'œ' or 'Œ' => _hasOe,
        'þ' or 'Þ' => _hasThorn,
        _ => false,
    };
}
