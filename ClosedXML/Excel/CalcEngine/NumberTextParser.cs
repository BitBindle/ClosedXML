using System;
using System.Globalization;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Parse a number with a sign, parentheses, the symbol of a currency and a percent sign for the conversion of a text to a number.
/// Spaces can be between these parts, but .NET does not accept them at each position, e.g. in <c> - 5</c> and <c>( 5 % )</c>.
/// </summary>
internal static class NumberTextParser
{
    /// <summary>
    /// Parse a number, or a whole number with a fraction, e.g. <c>1 1/2</c>. A sign, the symbol of a currency, a percent sign and
    /// a parenthesis can be before the number. The last three can also be after it. Each part can be in the text one time.
    /// </summary>
    /// <param name="text">The text to parse.</param>
    /// <param name="culture">The culture of the symbols and the separators.</param>
    /// <param name="result">The number, or <see cref="XLError.IncompatibleValue"/> if Excel has a limit for the number.</param>
    /// <returns>Has the text the form of a number?</returns>
    public static bool TryParse(ReadOnlySpan<char> text, CultureInfo culture, out OneOf<double, XLError> result)
    {
        result = XLError.IncompatibleValue;
        var format = culture.NumberFormat;
        var hasSign = false;
        var isNegative = false;
        var isInParentheses = false;
        var hasCurrency = false;
        var isPercent = false;

        // .NET also accepts this white space around a number without a symbol.
        text = text.Trim(" \t\n\v\f\r");
        while (!text.IsEmpty && !char.IsAsciiDigit(text[0]))
        {
            int length;
            if (!hasSign && !isInParentheses && GetSignLength(text, format, out isNegative) is > 0 and var signLength)
            {
                hasSign = true;
                length = signLength;
            }
            else if (text[0] == '(' && !hasSign && !isInParentheses)
            {
                isInParentheses = true;
                length = 1;
            }
            else if (!isPercent && GetPercentLength(text, format, atEnd: false) is > 0 and var percentLength)
            {
                isPercent = true;
                length = percentLength;
            }
            else if (!hasCurrency && GetCurrencyLength(text, culture, atEnd: false) is > 0 and var currencyLength)
            {
                hasCurrency = true;
                length = currencyLength;
            }
            else
            {
                break;
            }

            text = text[length..].TrimStart(' ');
        }

        // A group separator can be a no-break space. .NET writes it in a number, and it accepts it after the digits.
        var space = format.NumberGroupSeparator is [var separator] && char.IsWhiteSpace(separator) ? separator : ' ';
        text = TrimEnd(text, space);
        var isClosed = false;
        while (!text.IsEmpty && !char.IsAsciiDigit(text[^1]))
        {
            int length;
            if (text[^1] == ')' && isInParentheses && !isClosed)
            {
                isClosed = true;
                length = 1;
            }
            else if (!isPercent && GetPercentLength(text, format, atEnd: true) is > 0 and var percentLength)
            {
                isPercent = true;
                length = percentLength;
            }
            else if (!hasCurrency && GetCurrencyLength(text, culture, atEnd: true) is > 0 and var currencyLength)
            {
                hasCurrency = true;
                length = currencyLength;
            }
            else
            {
                break;
            }

            text = TrimEnd(text[..^length], space);
        }

        // Excel does not accept a percentage of a currency.
        if (isClosed != isInParentheses || text.IsEmpty || (hasCurrency && isPercent))
            return false;

        // A second currency can still be at the start or the end, because .NET accepts it there.
        var startsWithNumber = char.IsAsciiDigit(text[0]) || text.StartsWith(format.NumberDecimalSeparator) || text.StartsWith(format.CurrencyDecimalSeparator);
        var endsWithNumber = char.IsAsciiDigit(text[^1]) || text.EndsWith(format.NumberDecimalSeparator) || text.EndsWith(format.CurrencyDecimalSeparator);
        if (!startsWithNumber || !endsWithNumber)
            return false;

        double number;
        if (text.Contains('/'))
        {
            if (!FractionParser.TryParse(text, format, isPercent, out number))
                return false;

            result = isNegative || isInParentheses ? -number : number;
            return true;
        }

        // The percent sign adds an exponent to the digits.
        const int maxExponentLength = 16;
        Span<char> buffer = stackalloc char[ScalarValue.MaxNumberTextLength + maxExponentLength];
        if (!TryParseAmount(text, isPercent, hasCurrency, culture, buffer, out number, out var amount))
            return false;

        result = ScalarValue.LimitNumber(isNegative || isInParentheses ? -number : number, amount);
        return true;
    }

    /// <summary>
    /// Parse the digits. A percent sign decreases the exponent by 2. So the result is the nearest number of the text, and the
    /// digits can have the exponent 308.
    /// </summary>
    private static bool TryParseAmount(ReadOnlySpan<char> text, bool isPercent, bool hasCurrency, CultureInfo culture, Span<char> buffer, out double number, out ReadOnlySpan<char> amount)
    {
        const NumberStyles styles = NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands | NumberStyles.AllowExponent;
        amount = text;
        if (!isPercent)
            return ScalarValue.TryParseNumber(text, styles, culture, out number, hasCurrency);

        number = default;
        var exponent = 0;
        var exponentIndex = text.IndexOfAny('e', 'E');
        if (exponentIndex >= 0 && !int.TryParse(text[(exponentIndex + 1)..], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out exponent))
            return false;

        var digits = exponentIndex < 0 ? text : text[..exponentIndex];
        if (!buffer.TryWrite(CultureInfo.InvariantCulture, $"{digits}E{exponent - 2L}", out var length))
            return false;

        amount = buffer[..length];
        return ScalarValue.TryParseNumber(amount, styles, culture, out number, hasCurrency);
    }

    /// <summary>
    /// Get the length of the sign at the start of the text. Some cultures have a different negative sign, e.g. with a mark for the
    /// direction of the text. But Excel accepts the hyphen in each culture.
    /// </summary>
    private static int GetSignLength(ReadOnlySpan<char> text, NumberFormatInfo format, out bool isNegative)
    {
        isNegative = text[0] == '-';
        if (isNegative || text[0] == '+')
            return 1;

        isNegative = StartsWith(text, format.NegativeSign);
        return isNegative ? format.NegativeSign.Length : 0;
    }

    /// <summary>
    /// Get the length of the percent sign at the start or at the end of the text. Arabic and Persian have a different sign, or a
    /// mark for the direction of the text. But a user can write the ASCII sign in each culture.
    /// </summary>
    private static int GetPercentLength(ReadOnlySpan<char> text, NumberFormatInfo format, bool atEnd)
    {
        var symbol = format.PercentSymbol;
        if (symbol.Length > 0 && (atEnd ? text.EndsWith(symbol) : text.StartsWith(symbol)))
            return symbol.Length;

        return text[atEnd ? ^1 : 0] == '%' ? 1 : 0;
    }

    /// <summary>
    /// Get the length of the symbol of a currency at the start or at the end of the text. Excel accepts the euro in each culture and
    /// at both positions. The symbol of the culture must be at the position where the culture writes it. Japanese has the
    /// full-width symbol of the yen in .NET, but Excel also accepts the half-width one. The East Asian languages also have the dollar.
    /// </summary>
    private static int GetCurrencyLength(ReadOnlySpan<char> text, CultureInfo culture, bool atEnd)
    {
        const char euro = '\u20AC';
        const char yen = '\u00A5';
        const string fullWidthYen = "\uFFE5";

        var format = culture.NumberFormat;
        var symbol = format.CurrencySymbol;
        if (text[atEnd ? ^1 : 0] == euro || (symbol == fullWidthYen && !atEnd && text[0] == yen))
            return 1;

        if (!atEnd && LocalNumberText.IsEastAsian(culture))
        {
            const string americanDollar = "US$";
            const string taiwaneseDollar = "NT$";
            if (text.StartsWith('$'))
                return 1;

            if (text.StartsWith(americanDollar) || (text.StartsWith(taiwaneseDollar) && culture.Name.EndsWith("TW", StringComparison.Ordinal)))
                return americanDollar.Length;
        }

        // The patterns 1 and 3 are "n$" and "n $".
        if (format.CurrencyPositivePattern is 1 or 3 != atEnd || symbol.Length == 0)
            return 0;

        if (text.Length < symbol.Length)
            return 0;

        // A symbol can have a no-break space, but a user writes a space.
        var part = atEnd ? text[^symbol.Length..] : text[..symbol.Length];
        for (var i = 0; i < part.Length; ++i)
        {
            if (part[i] != symbol[i] && !(part[i] == ' ' && char.IsWhiteSpace(symbol[i])))
                return 0;
        }

        return symbol.Length;
    }

    /// <summary>
    /// Remove the spaces and the other space of the culture from the end.
    /// </summary>
    private static ReadOnlySpan<char> TrimEnd(ReadOnlySpan<char> text, char otherSpace)
    {
        while (text is [.., var last] && (last == ' ' || last == otherSpace))
            text = text[..^1];

        return text;
    }

    private static bool StartsWith(ReadOnlySpan<char> text, string symbol) => symbol.Length > 0 && text.StartsWith(symbol);
}
