using System;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using ClosedXML.Excel.CalcEngine.Functions;
using ClosedXML.Extensions;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// A representation of a value as a discriminated union.
    /// </summary>
    /// <remarks>
    /// A bare bone copy of <c>OneOf</c> that can be more optimized:
    /// <list type="bullet">
    ///   <item>readonly struct to get rid of defensive copies</item>
    ///   <item>struct can be smaller through offsets (based on NoBox)</item>
    ///   <item>allows to pass additional arguments to Match function to skip a need to instantiate a new lambda instance on each call and allow easier inlining.</item>
    /// </list>
    /// </remarks>
    internal readonly struct ScalarValue
    {
        private const int BlankValue = 0;
        private const int LogicalValue = 1;
        private const int NumberValue = 2;
        private const int TextValue = 3;
        private const int ErrorValue = 4;

        private readonly byte _index;
        private readonly bool _logical;
        private readonly double _number;
        private readonly string? _text;
        private readonly XLError _error;

        private ScalarValue(byte index, bool logical, double number, string? text, XLError error)
        {
            _index = index;
            _logical = logical;
            _number = number;
            _text = text;
            _error = error;
        }

        // The index selects the field that the constructor sets. This property only guards that rule.
        private string TextOrThrow => _text ?? throw new InvalidOperationException("The value is not a text.");

        /// <summary>
        /// A blank value of a scalar. It can behave as a 0 or empty string, depending on context.
        /// </summary>
        /// <example><c>A1+5</c> is a number 5, blank behaves as 0, <c>A1 &amp; "text"</c> is a "text", blank behaves as empty string.</example>
        public static readonly ScalarValue Blank = new(BlankValue, default, default, default, default);

        public bool IsBlank => _index == BlankValue;

        public bool IsLogical => _index == LogicalValue;

        public bool IsNumber => _index == NumberValue;

        public bool IsText => _index == TextValue;

        public bool IsError => _index == ErrorValue;

        public static ScalarValue From(bool logical) => new(LogicalValue, logical, default, default, default);

        public static ScalarValue From(double number) => new(NumberValue, default, number, default, default);

        public static ScalarValue From(string text)
        {
            if (text is null)
                throw new ArgumentNullException();

            return new ScalarValue(TextValue, default, default, text, default);
        }

        public static ScalarValue From(XLError error) => new(ErrorValue, default, default, default, error);

        public static implicit operator ScalarValue(bool logical) => From(logical);

        public static implicit operator ScalarValue(double number) => From(number);

        public static implicit operator ScalarValue(string text) => From(text);

        public static implicit operator ScalarValue(XLError error) => From(error);

        /// <summary>
        /// Get the value that a formula reads from a cell.
        /// </summary>
        /// <param name="cellValue">The value of the cell.</param>
        /// <param name="use1904DateSystem">Does the calculation use the 1904 date system? A cell with a date keeps its day in each date system.</param>
        public static ScalarValue From(XLCellValue cellValue, bool use1904DateSystem)
        {
            return cellValue.Type switch
            {
                XLDataType.Blank => ScalarValue.Blank,
                XLDataType.Boolean => cellValue.GetBoolean(),
                XLDataType.Number => cellValue.GetNumber(),
                XLDataType.Text => cellValue.GetText(),
                XLDataType.Error => cellValue.GetError(),
                XLDataType.DateTime => cellValue.GetSerialDateTime(use1904DateSystem),
                XLDataType.TimeSpan => cellValue.GetUnifiedNumber(),
                _ => throw new InvalidOperationException()
            };
        }

        public Boolean GetLogical() => IsLogical ? _logical : throw new InvalidCastException();

        public Double GetNumber() => IsNumber ? _number : throw new InvalidCastException();

        public string GetText() => IsText ? TextOrThrow : throw new InvalidCastException();

        public XLError GetError() => IsError ? _error : throw new InvalidCastException();

        internal XLCellValue ToCellValue()
        {
            // A number in a cell has no negative zero. The sum changes it to zero.
            return _index switch
            {
                BlankValue => 0, // The result value of a formula calculation can be blank, but result of formula in a cell value is never blank, but 0.
                LogicalValue => _logical,
                NumberValue => _number + 0.0,
                TextValue => TextOrThrow,
                ErrorValue => _error,
                _ => throw new InvalidOperationException()
            };
        }

        public TResult Match<TResult>(Func<TResult> transformBlank, Func<bool, TResult> transformLogical, Func<double, TResult> transformNumber, Func<string, TResult> transformText, Func<XLError, TResult> transformError)
        {
            return _index switch
            {
                BlankValue => transformBlank(),
                LogicalValue => transformLogical(_logical),
                NumberValue => transformNumber(_number),
                TextValue => transformText(TextOrThrow),
                ErrorValue => transformError(_error),
                _ => throw new InvalidOperationException()
            };
        }

        public TResult Match<TResult, TParam1>(TParam1 param, Func<TParam1, TResult> transformBlank, Func<bool, TParam1, TResult> transformLogical, Func<double, TParam1, TResult> transformNumber, Func<string, TParam1, TResult> transformText, Func<XLError, TParam1, TResult> transformError)
        {
            return _index switch
            {
                BlankValue => transformBlank(param),
                LogicalValue => transformLogical(_logical, param),
                NumberValue => transformNumber(_number, param),
                TextValue => transformText(TextOrThrow, param),
                ErrorValue => transformError(_error, param),
                _ => throw new InvalidOperationException()
            };
        }

        public TResult Match<TResult, TParam1, TParam2>(TParam1 param1, TParam2 param2, Func<TParam1, TParam2, TResult> transformBlank, Func<bool, TParam1, TParam2, TResult> transformLogical, Func<double, TParam1, TParam2, TResult> transformNumber, Func<string, TParam1, TParam2, TResult> transformText, Func<XLError, TParam1, TParam2, TResult> transformError)
        {
            return _index switch
            {
                BlankValue => transformBlank(param1, param2),
                LogicalValue => transformLogical(_logical, param1, param2),
                NumberValue => transformNumber(_number, param1, param2),
                TextValue => transformText(TextOrThrow, param1, param2),
                ErrorValue => transformError(_error, param1, param2),
                _ => throw new InvalidOperationException()
            };
        }

        public AnyValue ToAnyValue()
        {
            return _index switch
            {
                BlankValue => AnyValue.Blank,
                LogicalValue => _logical,
                NumberValue => _number,
                TextValue => TextOrThrow,
                ErrorValue => _error,
                _ => throw new InvalidOperationException()
            };
        }

        /// <summary>
        /// Convert value to text. Error is not convertible.
        /// </summary>
        public OneOf<string, XLError> ToText(CultureInfo culture)
        {
            // The text of a number (e.g. the decimal separator) and of a logical value depends on the language.
            if (_index is NumberValue or LogicalValue)
                CalculationRecorder.Current?.Locale();

            return _index switch
            {
                BlankValue => string.Empty,
                LogicalValue => _logical ? "TRUE" : "FALSE",
                NumberValue => NumberToText(_number, culture),
                TextValue => TextOrThrow,
                ErrorValue => _error,
                _ => throw new InvalidOperationException()
            };
        }

        /// <summary>
        /// Convert a number to a text, as the operator <c>&amp;</c> does. The text has at most 15 significant digits. It
        /// has an exponent only if the text without the exponent is longer than 20 characters.
        /// </summary>
        private static string NumberToText(double number, CultureInfo culture)
        {
            // It is also the text of a negative zero.
            if (number == 0)
                return "0";

            // Excel does not write a number below this one, but it writes the sign.
            const double minNormal = 2.2250738585072014e-308;
            if (Math.Abs(number) < minNormal)
                return number < 0 ? "-0" : "0";

            return Functions.SignificantDigits.Read(number).ToText(culture.NumberFormat);
        }

        /// <summary>
        /// Convert value to number. Error is not convertible.
        /// </summary>
        /// <param name="ctx">The context with the culture, the clock and the date system for the conversion of a text.</param>
        public OneOf<double, XLError> ToNumber(CalcContext ctx)
        {
            return _index switch
            {
                BlankValue => 0,
                LogicalValue => _logical ? 1.0 : 0.0,
                NumberValue => _number,
                TextValue => TextToNumber(TextOrThrow, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem, isArgument: true),
                ErrorValue => _error,
                _ => throw new InvalidOperationException()
            };
        }

        /// <summary>
        /// Parse text to a scalar value. Generally used in formulas or autofilter.
        /// </summary>
        /// <param name="text">Text to parse.</param>
        /// <param name="culture">Culture used for parsing numbers or dates.</param>
        /// <param name="timeProvider">Clock used to parse a date text without a year.</param>
        /// <param name="use1904DateSystem">Is a serial date of a date text in the 1904 date system?</param>
        /// <returns>Parsed scalar value.</returns>
        public static ScalarValue Parse(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem)
        {
            if (text is null)
                return Blank;
            if (text.Length == 0)
                return Blank;
            // The names of the logical and the error values depend on the language.
            if (StringComparer.OrdinalIgnoreCase.Equals("TRUE", text))
            {
                CalculationRecorder.Current?.Locale();
                return true;
            }
            if (StringComparer.OrdinalIgnoreCase.Equals("FALSE", text))
            {
                CalculationRecorder.Current?.Locale();
                return false;
            }
            if (TextToNumber(text, culture, timeProvider, use1904DateSystem).TryPickT0(out var number, out _))
                return number;
            if (XLErrorParser.TryParseError(text, out var error))
            {
                CalculationRecorder.Current?.Locale();
                return error;
            }

            return text;
        }

        /// <summary>
        /// The count of significant digits that Excel reads from the text of a number. The other digits are zeros.
        /// </summary>
        internal const int MaxNumberDigits = 15;

        /// <summary>
        /// The length of the longest text that can be a number, a date or a time.
        /// </summary>
        internal const int MaxNumberTextLength = 255;

        /// <summary>
        /// Convert the text of a number, a date or a time to a number.
        /// </summary>
        /// <param name="text">The text to convert.</param>
        /// <param name="culture">The culture of the separators and of the date patterns.</param>
        /// <param name="timeProvider">The clock that gives the year of a date without a year.</param>
        /// <param name="use1904DateSystem">Is the serial date in the 1904 date system?</param>
        /// <param name="isArgument">
        /// Does an operator or an argument of a function convert the text? Then a space before a date is a part of the date, so
        /// <c>" 2024-03-15"</c> is not a date. The function <c>VALUE</c> ignores this space.
        /// </param>
        public static OneOf<double, XLError> TextToNumber(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem, bool isArgument = false)
        {
            if (string.IsNullOrWhiteSpace(text) || text.Length > MaxNumberTextLength)
                return XLError.IncompatibleValue;

            // Each number, percent, fraction, date and time has a digit. A text without a digit is not a number. This check also
            // stops texts such as 'Infinity' or 'NaN'. The spaces of the text are important for a date.
            var dateText = text;
            text = LocalNumberText.ToAscii(text, culture);

            // The digits, the separators and the date patterns depend on the locale, also when the text is not a number.
            CalculationRecorder.Current?.LocaleIfDigit(text);
            if (text.AsSpan().IndexOfAnyInRange('0', '9') < 0)
                return XLError.IncompatibleValue;

            // Numbers without a symbol. This is the faster check.
            // Format 1 '0'
            //        2 '0.00'
            //        3 '#,##0'
            //        4 '#,##0.00'
            //       11 '0.00E+00'
            //       48 '##0.0E+0'
            // .NET also accepts a control character around the number, e.g. a tab. Excel accepts only spaces.
            var numberText = text.AsSpan().Trim(' ');
            if (numberText[0] is not (>= '\t' and <= '\r') && numberText[^1] is not (>= '\t' and <= '\r') &&
                TryParseNumber(numberText, NumberStyles.Float | NumberStyles.AllowThousands, culture, out var number))
                return LimitNumber(number, text);

            // Numbers with parentheses or the symbol of a currency, percents and fractions.
            // Format 9 '0%'
            //       10 '0.00%'
            //       12 '# ?/?'
            //       13 '# ??/??'
            if (NumberTextParser.TryParse(text, culture, out var result))
                return result;

            // In an argument, the space is an empty first part of the date. With it, Excel reads only a day and the name of a month.
            if (isArgument && dateText.StartsWith(' ') && !DateTextParser.IsDayWithMonthName(text, culture))
                return XLError.IncompatibleValue;

            if (LocalNumberText.HasDateSpaces(dateText, culture) && AsciiToSerialDateTime(text, culture, timeProvider, use1904DateSystem, out var serialDateTime))
                return serialDateTime;

            return XLError.IncompatibleValue;
        }

        /// <summary>
        /// Parse a number. As for a number that a user writes in a cell, Excel replaces the digits after the first 15 with zeros.
        /// </summary>
        /// <param name="text">The text of the number.</param>
        /// <param name="styles">The permitted parts of the number.</param>
        /// <param name="culture">
        /// The culture of the separators. Excel has the same separators for a number and for a currency. But some cultures have
        /// different ones in .NET, e.g. <c>de-AT</c> and <c>fr-CH</c>. For this reason, the text can have the separators of both.
        /// </param>
        /// <param name="number">The parsed number.</param>
        /// <param name="isCurrency">Do the separators of a currency come first?</param>
        internal static bool TryParseNumber(ReadOnlySpan<char> text, NumberStyles styles, CultureInfo culture, out double number, bool isCurrency = false)
        {
            var format = culture.NumberFormat;
            if (!HasOtherSeparator(text, format.CurrencyDecimalSeparator, format.NumberDecimalSeparator) &&
                !HasOtherSeparator(text, format.CurrencyGroupSeparator, format.NumberGroupSeparator))
                return TryParseNumber(text, styles, format, out number);

            if (!isCurrency && TryParseNumber(text, styles, format, out number))
                return true;

            var currencyFormat = (NumberFormatInfo)format.Clone();
            currencyFormat.NumberDecimalSeparator = format.CurrencyDecimalSeparator;
            currencyFormat.NumberGroupSeparator = format.CurrencyGroupSeparator;
            return TryParseNumber(text, styles, currencyFormat, out number) || (isCurrency && TryParseNumber(text, styles, format, out number));

            static bool HasOtherSeparator(ReadOnlySpan<char> text, string currencySeparator, string numberSeparator) =>
                currencySeparator != numberSeparator && text.Contains(currencySeparator, StringComparison.Ordinal);
        }

        private static bool TryParseNumber(ReadOnlySpan<char> text, NumberStyles styles, NumberFormatInfo format, out double number)
        {
            // Hebrew and Arabic have a mark for the direction of the text before the hyphen. A user writes only the hyphen.
            if (format.NegativeSign is { Length: > 1 } sign && text.Contains('-') && !text.Contains(sign, StringComparison.Ordinal))
            {
                format = (NumberFormatInfo)format.Clone();
                format.NegativeSign = "-";
            }

            // The text of a percentage can be longer than the text of the cell, because it has an additional exponent.
            number = default;
            if (text.Length > MaxNumberTextLength || !double.TryParse(text, styles, format, out number) || !HasValidGroups(text, format))
                return false;

            if (text.Length > MaxNumberDigits)
            {
                Span<char> cutText = stackalloc char[MaxNumberTextLength];
                cutText = cutText[..text.Length];
                text.CopyTo(cutText);
                if (CutDigits(cutText) && !double.TryParse(cutText, styles, format, out number))
                    return false;
            }

            number = ConvertDigits(text, number);
            return true;
        }

        /// <summary>
        /// Convert a number as Excel does. Excel does not always read the nearest number, e.g. 4022800.8089835998 for
        /// <c>4022800.8089836</c>. The zeros at the end also have an effect, e.g. 538.9231957760001 for <c>538.9231957760</c>.
        /// </summary>
        /// <param name="text">The text of the number.</param>
        /// <param name="number">The nearest double of the first <see cref="MaxNumberDigits"/> digits.</param>
        internal static double ConvertDigits(ReadOnlySpan<char> text, double number)
        {
            return double.IsNormal(number)
                ? Functions.SignificantDigits.Read(number).ToDouble(Math.Min(CountDigits(text), MaxNumberDigits))
                : number;
        }

        /// <summary>
        /// Count the significant digits in the text of a number, also the zeros at the end. An exponent has no significant digits.
        /// </summary>
        private static int CountDigits(ReadOnlySpan<char> text)
        {
            var digits = 0;
            foreach (var c in text)
            {
                if (digits > 0 && c is 'e' or 'E')
                    break;

                if (char.IsAsciiDigit(c) && (digits > 0 || c != '0'))
                    digits++;
            }

            return digits;
        }

        /// <summary>
        /// Replace the digits of a number after the first <see cref="MaxNumberDigits"/> significant digits with zeros. The exponent
        /// does not change.
        /// </summary>
        /// <param name="text">The text of the number. Characters that are not digits, e.g. a sign, do not change.</param>
        /// <returns>Does the number have a different value now?</returns>
        internal static bool CutDigits(Span<char> text)
        {
            var digits = 0;
            var isCut = false;
            foreach (ref var c in text)
            {
                if (digits > 0 && c is 'e' or 'E')
                    break;

                if (!char.IsAsciiDigit(c) || (digits == 0 && c == '0') || ++digits <= MaxNumberDigits)
                    continue;

                isCut |= c != '0';
                c = '0';
            }

            return isCut;
        }

        /// <summary>
        /// Get the value of a number that a text has. Excel has a limit for the exponent. It does not keep a number below
        /// 2.2250738585072014E-308.
        /// </summary>
        /// <param name="number">The parsed number.</param>
        /// <param name="text">The text of the number.</param>
        internal static OneOf<double, XLError> LimitNumber(double number, ReadOnlySpan<char> text)
        {
            const double maxNumber = 1e308;
            const double minNumber = 1e-309;
            const double minNormal = 2.2250738585072014e-308;
            const int maxExponent = 308;

            var size = Math.Abs(number);
            if (size > minNormal)
                return size < maxNumber ? number : XLError.IncompatibleValue;

            if (size < minNumber && (size > 0 || HasLargeExponent(text)))
                return XLError.IncompatibleValue;

            // The constant 0 would be the first error value.
            return OneOf<double, XLError>.FromT0(0);

            // The parsed number is zero also for a small number such as 1E-999. Excel has the same limit for the exponent of a zero
            // without its decimal places. So it refuses the texts 0E-309 and 0.0E-308, but not 0.0E309.
            static bool HasLargeExponent(ReadOnlySpan<char> text)
            {
                var exponent = 0d;
                var index = text.LastIndexOfAny('e', 'E');
                if (index >= 0)
                {
                    // A parenthesis or the symbol of a currency can be after the digits.
                    var exponentText = text[(index + 1)..];
                    exponentText = exponentText[..(exponentText.LastIndexOfAnyInRange('0', '9') + 1)];
                    if (!double.TryParse(exponentText, NumberStyles.Integer, CultureInfo.InvariantCulture, out exponent))
                        return false;

                    text = text[..index];
                }

                if (text.IndexOfAnyInRange('1', '9') >= 0)
                    return Math.Abs(exponent) > maxExponent;

                var decimals = text[(text.LastIndexOfAny('.', ',') is >= 0 and var separator ? separator + 1 : text.Length)..];
                foreach (var c in decimals)
                    exponent -= char.IsAsciiDigit(c) ? 1 : 0;

                return Math.Abs(exponent) > maxExponent;
            }
        }

        /// <summary>
        /// Does the integer part of a number have valid separators of thousands? .NET accepts them at each position. But
        /// Excel needs three digits or more after the last separator, e.g. <c>1,2345</c>, and a digit that is not zero before
        /// the first separator, e.g. <c>043,472</c>. Three digits must be between two separators, or the text is a date in
        /// some languages, e.g. <c>15.3.2024</c>. A culture can also have a different size, e.g. two digits in <c>en-IN</c>.
        /// </summary>
        internal static bool HasValidGroups(ReadOnlySpan<char> text, NumberFormatInfo format)
        {
            // .NET also reads a text without a digit as a number, e.g. "NaN". A culture can have no separator.
            if (format.NumberGroupSeparator.Length == 0 || text.IndexOfAnyInRange('0', '9') < 0)
                return true;

            // The symbol of a currency can also have the character of a separator, e.g. "kr." in Danish.
            var number = text[text.IndexOfAnyInRange('0', '9')..(text.LastIndexOfAnyInRange('0', '9') + 1)];
            var end = number.IndexOf(format.NumberDecimalSeparator, StringComparison.Ordinal);
            if (end < 0)
                end = number.IndexOfAny('e', 'E');

            var integerPart = end < 0 ? number : number[..end];
            var first = integerPart.IndexOf(format.NumberGroupSeparator, StringComparison.Ordinal);
            if (first < 0)
                return true;

            if (integerPart[..first].IndexOfAnyInRange('1', '9') < 0)
                return false;

            var separatorLength = format.NumberGroupSeparator.Length;
            var rest = integerPart[(first + separatorLength)..];
            int next;
            while ((next = rest.IndexOf(format.NumberGroupSeparator, StringComparison.Ordinal)) >= 0)
            {
                if (next == 0 || (next != 3 && !format.NumberGroupSizes.AsSpan().Contains(next)))
                    return false;

                rest = rest[(next + separatorLength)..];
            }

            return rest.Length >= 3;
        }

        private static readonly string[] DateFormat15DatePatterns = { "d-MMM-yyyy", "d-MMMM-yyyy", "d-MMM-yy", "d-MMMM-yy" };

        // The patterns with 24 hours are first, because the text for AM and PM can be empty.
        private static readonly string[] DateFormat15Patterns =
        {
            "d-MMM-yyyy", "d-MMMM-yyyy", "d-MMM-yy", "d-MMMM-yy",
            "d-MMM-yyyy H:m", "d-MMMM-yyyy H:m", "d-MMM-yy H:m", "d-MMMM-yy H:m",
            "d-MMM-yyyy h:m tt", "d-MMMM-yyyy h:m tt", "d-MMM-yy h:m tt", "d-MMMM-yy h:m tt",
        };

        private static readonly string[] DateFormat15PatternsWithSeconds =
        {
            "d-MMM-yyyy", "d-MMMM-yyyy", "d-MMM-yy", "d-MMMM-yy",
            "d-MMM-yyyy H:m", "d-MMMM-yyyy H:m", "d-MMM-yy H:m", "d-MMMM-yy H:m",
            "d-MMM-yyyy h:m tt", "d-MMMM-yyyy h:m tt", "d-MMM-yy h:m tt", "d-MMMM-yy h:m tt",
            "d-MMM-yyyy H:m:s", "d-MMMM-yyyy H:m:s", "d-MMM-yy H:m:s", "d-MMMM-yy H:m:s",
            "d-MMM-yyyy h:m:s tt", "d-MMMM-yyyy h:m:s tt", "d-MMM-yy h:m:s tt", "d-MMMM-yy h:m:s tt",
        };

        public static bool ToSerialDateTime(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem, out double serialDateTime)
        {
            serialDateTime = default;
            if (text.Length > MaxNumberTextLength)
                return false;

            // The spaces, the date patterns and the names of the months depend on the locale.
            var ascii = LocalNumberText.ToAscii(text, culture);
            CalculationRecorder.Current?.LocaleIfDigit(ascii);
            return LocalNumberText.HasDateSpaces(text, culture) && AsciiToSerialDateTime(ascii, culture, timeProvider, use1904DateSystem, out serialDateTime);
        }

        /// <summary>
        /// Read a date or a time from a text without the characters that <see cref="LocalNumberText.ToAscii"/> replaces.
        /// </summary>
        private static bool AsciiToSerialDateTime(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem, out double serialDateTime)
        {
            // Excel does not ignore a tab or an end of a line, but .NET does.
            if (text.AsSpan().ContainsAnyInRange('\t', '\r') || DateTimeParser.HasUnknownDayPeriod(text, culture))
            {
                serialDateTime = default;
                return false;
            }

            text = RemoveHyphenAfterTime(LocalNumberText.ReplaceWords(text, culture, timeProvider), culture, timeProvider, use1904DateSystem);
            return TryParseDate(text, culture, timeProvider, use1904DateSystem, hasTime: true, out serialDateTime) ||
                   TryParseTime(text, culture, out serialDateTime) ||
                   TryParseDateAndTime(text, culture, timeProvider, use1904DateSystem, out serialDateTime);
        }

        /// <summary>
        /// Replace a hyphen after a time with a space. Excel ignores it at the end of a text, e.g. <c>1:30-</c>, and it can be between
        /// a time and a date, e.g. <c>1:30-5-5</c>.
        /// </summary>
        private static string RemoveHyphenAfterTime(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem)
        {
            var colon = text.LastIndexOf(':');
            if (colon < 0)
                return text;

            // The last digit of the time is before the hyphen. In "1:-5", the hyphen is not after the time.
            var hyphen = text.IndexOf('-', colon);
            var lastPart = hyphen < 0 ? [] : text.AsSpan(colon + 1, hyphen - colon - 1).Trim(' ');
            if (lastPart.IsEmpty || lastPart.ContainsAnyExceptInRange('0', '9'))
                return text;

            var date = text[(hyphen + 1)..].Trim(' ');
            if (date.Length == 0)
                return text[..hyphen].TrimEnd(' ');

            return TryParseDate(date, culture, timeProvider, use1904DateSystem, hasTime: false, out _)
                ? string.Concat(text.AsSpan(0, hyphen), " ", date)
                : text;
        }

        /// <summary>
        /// Parse a date and a time that are not in the patterns of a culture. The hour can be 24 or more, or it has no minutes, e.g.
        /// <c>2026/7/7 6 PM</c>. The time can also be first. The minutes and the seconds are less than 60. The text has only one
        /// time.
        /// </summary>
        private static bool TryParseDateAndTime(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem, out double serialDateTime)
        {
            serialDateTime = default;
            if (HasLargeMinutesOrSeconds(text))
                return false;

            text = text.Trim(' ');
            var secondStart = 0;
            for (var i = text.IndexOf(' '); i >= 0; i = text.IndexOf(' ', secondStart))
            {
                // The time is the faster check, and it has no letter before its first digit.
                secondStart = i + text.AsSpan(i).IndexOfAnyExcept(' ');
                var canStartWithTime = char.IsAsciiDigit(text[0]);
                var canEndWithTime = char.IsAsciiDigit(text[secondStart]);
                if (!canStartWithTime && !canEndWithTime)
                    continue;

                var first = text[..i];
                var second = text[secondStart..];
                if ((canEndWithTime && TryParseTimeAfterDate(second, culture, out var time) && TryParseDate(first, culture, timeProvider, use1904DateSystem, hasTime: false, out var date)) ||
                    (canStartWithTime && TryParseTime(first, culture, out time) && TryParseDate(second, culture, timeProvider, use1904DateSystem, hasTime: false, out date)))
                {
                    // The last date of Excel is 9999-12-31.
                    const double endOfDates = 2958466;
                    serialDateTime = date + time;
                    return serialDateTime < (use1904DateSystem ? endOfDates - XLHelper.Calendar1904Offset : endOfDates);
                }
            }

            return false;

            static bool HasLargeMinutesOrSeconds(string text)
            {
                for (var i = text.IndexOf(':'); i >= 0; i = text.IndexOf(':', i + 1))
                {
                    var number = text.AsSpan(i + 1).TrimStart(' ');
                    var length = number.IndexOfAnyExceptInRange('0', '9');
                    if (int.TryParse(length < 0 ? number : number[..length], NumberStyles.None, CultureInfo.InvariantCulture, out var value) && value >= 60)
                        return true;
                }

                return false;
            }
        }

        /// <summary>
        /// If a date of the culture can have points, Excel does not read a point as the decimal separator of a time. For a time
        /// after a date, it ignores the point and the digits after it. It refuses such a time before a date.
        /// </summary>
        private static bool TryParseTimeAfterDate(string text, CultureInfo culture, out double serialTime)
        {
            var point = text.LastIndexOf('.');
            var hasIgnoredFraction = point >= 0 &&
                                     text.AsSpan(0, point).Count(':') is 1 or 2 &&
                                     point + 1 < text.Length &&
                                     !text.AsSpan(point + 1).ContainsAnyExceptInRange('0', '9') &&
                                     DateTimeParser.HasPointOnlyInDate(culture);
            return TryParseTime(hasIgnoredFraction ? text[..point] : text, culture, out serialTime);
        }

        private static bool TryParseTime(string text, CultureInfo culture, out double serialTime)
        {
            // Format 18 'h:mm AM/PM', works for both localized and AM/PM literal
            // Format 19 'h:mm:ss AM/PM'
            if (DateTimeParser.TryParseTimeOfDay(text, culture, out var timeOfDay))
            {
                serialTime = timeOfDay.ToOADate();
                return true;
            }

            // Time span uses a different parser from time of a day.
            // Format 20 'h:mm'
            //        21 'h:mm:ss'
            //        47 'mm:ss.0'
            if (TimeSpanParser.TryParseTime(text, culture, out var timeSpan))
            {
                serialTime = timeSpan.ToSerialDateTime();
                return true;
            }

            serialTime = default;
            return false;
        }

        /// <summary>
        /// Parse a date, optionally with a time in one of the patterns of the culture.
        /// </summary>
        /// <param name="text">The text to parse.</param>
        /// <param name="culture">The culture of the patterns and of the names of months.</param>
        /// <param name="timeProvider">The clock that gives the year of a date without a year.</param>
        /// <param name="use1904DateSystem">Is the serial date in the 1904 date system?</param>
        /// <param name="hasTime">Can the text have a time after the date?</param>
        /// <param name="serialDateTime">The parsed date.</param>
        private static bool TryParseDate(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem, bool hasTime, out double serialDateTime)
        {
            const DateTimeStyles dateStyle = DateTimeStyles.NoCurrentDateDefault | DateTimeStyles.AllowInnerWhite | DateTimeStyles.AllowTrailingWhite;
            culture = culture.WithGregorianCalendar();

            // The patterns accept "1:30PM" after a date, but Excel needs a space before the letters. Only a date can end with such a text.
            hasTime = hasTime && !DateTimeParser.HasTextAfterLastDigit(text);

            // This date varies by the culture. Keep first before other standard patterns. Must be for both yy and yyyy.
            // Format 14 : short date (for en 'm/d/yyyy')
            // Format 22 : short date + hours (for en 'm/d/yyyy h:mm')
            if (DateTimeParser.TryParseCultureDate(text, culture, hasTime, out var dateFormat14Or22))
            {
                return ToSerialDate(DateTextParser.LimitTwoDigitYear(dateFormat14Or22, text), out serialDateTime);
            }

            // Dates with two or three fields, e.g. format 16 'd-mmm' and format 17 'mmm-yy'.
            if (DateTextParser.TryParse(text, culture, timeProvider, out var date))
                return TryGetSerialDate(date, use1904DateSystem, out serialDateTime);

            // Date with names of months. The names of months differ across cultures.
            // Format 15 'd-mmm-yy', optionally with time (e.g. '15-Jan-2011 3:30 PM' or '15-Jan-2011 15:30:45')
            var dateFormat15Patterns = !hasTime ? DateFormat15DatePatterns
                : DateTimeParser.MayHaveDateWithSeconds(text, culture) ? DateFormat15PatternsWithSeconds
                : DateFormat15Patterns;
            if (DateTime.TryParseExact(text, dateFormat15Patterns, culture, dateStyle, out var dateFormat15))
            {
                return ToSerialDate(DateTextParser.LimitTwoDigitYear(dateFormat15, text), out serialDateTime);
            }

            serialDateTime = default;
            return false;

            bool ToSerialDate(DateTime dateTime, out double serialDate) => TryGetSerialDate(dateTime, use1904DateSystem, out serialDate);
        }

        /// <summary>
        /// Get the serial date of a date from a text. A text with a date before the first year of the date system is not a date.
        /// </summary>
        internal static bool TryGetSerialDate(DateTime dateTime, bool use1904DateSystem, out double serialDate)
        {
            // Check the year before the conversion, because a date in the years 1 to 99 has no serial date.
            var hasSerialDate = dateTime.Year >= (use1904DateSystem ? 1904 : 1900);
            serialDate = hasSerialDate ? dateTime.ToSerialDateTime(use1904DateSystem) : default;
            return hasSerialDate;
        }

        private static bool TryGetSerialDate((int Year, int Month, int Day) date, bool use1904DateSystem, out double serialDate)
        {
            const int nonexistentDay = 60;
            if (!DateTextParser.IsNonexistentDay(date))
                return TryGetSerialDate(new DateTime(date.Year, date.Month, date.Day), use1904DateSystem, out serialDate);

            serialDate = nonexistentDay;
            return !use1904DateSystem;
        }

        public bool TryPickLogical(out bool logical)
        {
            if (_index == LogicalValue)
            {
                logical = _logical;
                return true;
            }

            logical = default;
            return false;
        }

        public bool TryPickNumber(out double number)
        {
            return TryPickNumber(out number, out _);
        }

        public bool TryPickNumber(out double number, out XLError error)
        {
            if (_index == NumberValue)
            {
                number = _number;
                error = default;
                return true;
            }

            number = default;
            error = IsError ? _error : XLError.IncompatibleValue;
            return false;
        }

        /// <summary>
        /// Try to pick a number (interpret blank as number 0).
        /// </summary>
        public bool TryPickNumberOrBlank(out double number, out XLError error)
        {
            if (_index == NumberValue)
            {
                number = _number;
                error = default;
                return true;
            }

            // This is mostly useful for unified approach area + array. Literal array
            // can't contain blanks, but area can. In most cases, blank is interpreted as 0.
            if (_index == BlankValue)
            {
                number = 0;
                error = default;
                return true;
            }

            number = default;
            error = IsError ? _error : XLError.IncompatibleValue;
            return false;
        }

        public bool TryPickText([NotNullWhen(true)] out string? text, out XLError error)
        {
            if (_index == TextValue)
            {
                text = TextOrThrow;
                error = default;
                return true;
            }

            text = default;
            error = _index == ErrorValue ? _error : XLError.IncompatibleValue;
            return false;
        }

        public bool TryPickError(out XLError error)
        {
            if (_index == ErrorValue)
            {
                error = _error;
                return true;
            }

            error = default;
            return false;
        }

        /// <summary>
        /// Does this value have same type as the other one?
        /// </summary>
        public bool HaveSameType(ScalarValue other) => _index == other._index;

        /// <summary>
        /// Get the logical value, if it is either blank (false), logical or number (0 = false, otherwise true)a text <c>TRUE</c> or <c>FALSE</c> (case insensitive).
        /// </summary>
        /// <remarks>Used for coercion in functions.</remarks>
        public bool TryCoerceLogicalOrBlankOrNumberOrText(out Boolean value, out XLError error)
        {
            // Excel reads a text as a logical value only in the language of the application.
            if (_index == TextValue)
                CalculationRecorder.Current?.Locale();

            switch (_index)
            {
                case BlankValue:
                    value = false;
                    error = default;
                    return true;
                case LogicalValue:
                    value = _logical;
                    error = default;
                    return true;
                case NumberValue:
                    value = !Functions.XLMath.IsZeroAsLogical(_number);
                    error = default;
                    return true;
                case TextValue when (StringComparer.OrdinalIgnoreCase.Equals(TextOrThrow, "TRUE")):
                    value = true;
                    error = default;
                    return true;
                case TextValue when (StringComparer.OrdinalIgnoreCase.Equals(TextOrThrow, "FALSE")):
                    value = false;
                    error = default;
                    return true;
                case ErrorValue:
                    value = default;
                    error = _error;
                    return false;
                default:
                    value = default;
                    error = XLError.IncompatibleValue;
                    return false;
            }
        }

        public override string ToString()
        {
            return _index switch
            {
                BlankValue => "Blank",
                LogicalValue => _logical.ToString().ToUpper(),
                NumberValue => _number.ToString(CultureInfo.InvariantCulture),
                TextValue => TextOrThrow,
                ErrorValue => _error.ToDisplayString(),
                _ => throw new InvalidOperationException("Invalid type of scalar value.")
            };
        }
    }
}
