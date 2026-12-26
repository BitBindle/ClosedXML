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
            return _index switch
            {
                BlankValue => 0, // The result value of a formula calculation can be blank, but result of formula in a cell value is never blank, but 0.
                LogicalValue => _logical,
                NumberValue => _number,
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
        /// has an exponent only if the text without the exponent is longer than 20 characters. The rules are from the
        /// comparison with Excel in the class <c>NumberToTextConverter</c> of Apache POI.
        /// </summary>
        private static string NumberToText(double number, CultureInfo culture)
        {
            // It is also the text of a negative zero.
            if (number == 0)
                return "0";

            // Excel does not write a number below this one, but it writes the sign.
            const double minNormal = 2.2250738585072014e-308;
            if (Math.Abs(number) < minNormal)
                return number < 0 ? culture.NumberFormat.NegativeSign + "0" : "0";

            const int maxTextLength = 20;
            if (Math.Abs(number) is >= 1e-19 and < 1e20)
            {
                // The text of a decimal never has an exponent. The decimal has at most 28 digits after the decimal
                // point, but such a text is too long.
                var text = XLMath.ToDecimalAt15Digits(number).ToString(culture);
                var length = number < 0 ? text.Length - culture.NumberFormat.NegativeSign.Length : text.Length;
                if (length <= maxTextLength)
                    return text;
            }

            // An exponent with three digits leaves less space for the other digits. Excel already does it for the exponent 99.
            var hasLongExponent = Math.Abs(number) is < 1e-98 or >= 1e99;
            return number.ToString(hasLongExponent ? "0.#############E+00" : "0.##############E+00", culture);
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
                TextValue => TextToNumber(TextOrThrow, ctx.Culture, ctx.TimeProvider, ctx.Use1904DateSystem),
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

        public static OneOf<double, XLError> TextToNumber(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem)
        {
            if (string.IsNullOrWhiteSpace(text) || text.Length > MaxNumberTextLength)
                return XLError.IncompatibleValue;

            // Each number, percent, fraction, date and time has an ASCII digit. A text without a
            // digit is not a number. This check also stops texts such as 'Infinity' or 'NaN'.
            if (text.AsSpan().IndexOfAnyInRange('0', '9') < 0)
                return XLError.IncompatibleValue;

            // The separators and the date patterns depend on the locale, also when the text is not a number.
            CalculationRecorder.Current?.Locale();

            // Numbers without a symbol. This is the faster check.
            // Format 1 '0'
            //        2 '0.00'
            //        3 '#,##0'
            //        4 '#,##0.00'
            //       11 '0.00E+00'
            //       48 '##0.0E+0'
            if (TryParseNumber(text, NumberStyles.Float | NumberStyles.AllowThousands, culture, out var number))
                return LimitNumber(number, text);

            // Numbers with parentheses or the symbol of a currency, percents and fractions.
            // Format 9 '0%'
            //       10 '0.00%'
            //       12 '# ?/?'
            //       13 '# ??/??'
            if (NumberTextParser.TryParse(text, culture, out var result))
                return result;

            if (ToSerialDateTime(text, culture, timeProvider, use1904DateSystem, out var serialDateTime))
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
            if (format.CurrencyDecimalSeparator == format.NumberDecimalSeparator && format.CurrencyGroupSeparator == format.NumberGroupSeparator)
                return TryParseNumber(text, styles, format, out number);

            if (!isCurrency && TryParseNumber(text, styles, format, out number))
                return true;

            var currencyFormat = (NumberFormatInfo)format.Clone();
            currencyFormat.NumberDecimalSeparator = format.CurrencyDecimalSeparator;
            currencyFormat.NumberGroupSeparator = format.CurrencyGroupSeparator;
            return TryParseNumber(text, styles, currencyFormat, out number) || (isCurrency && TryParseNumber(text, styles, format, out number));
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

            if (text.Length <= MaxNumberDigits)
                return true;

            Span<char> cutText = stackalloc char[MaxNumberTextLength];
            cutText = cutText[..text.Length];
            text.CopyTo(cutText);
            return !CutDigits(cutText) || double.TryParse(cutText, styles, format, out number);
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

        private static readonly string[] DateFormat15Patterns =
        {
            "d-MMM-yyyy", "d-MMMM-yyyy", "d-MMM-yy", "d-MMMM-yy",
            "d-MMM-yyyy h:m tt", "d-MMMM-yyyy h:m tt", "d-MMM-yy h:m tt", "d-MMMM-yy h:m tt",
            "d-MMM-yyyy H:m", "d-MMMM-yyyy H:m", "d-MMM-yy H:m", "d-MMMM-yy H:m",
        };

        private static readonly string[] DateFormat15PatternsWithSeconds =
        {
            "d-MMM-yyyy", "d-MMMM-yyyy", "d-MMM-yy", "d-MMMM-yy",
            "d-MMM-yyyy h:m tt", "d-MMMM-yyyy h:m tt", "d-MMM-yy h:m tt", "d-MMMM-yy h:m tt",
            "d-MMM-yyyy H:m", "d-MMMM-yyyy H:m", "d-MMM-yy H:m", "d-MMMM-yy H:m",
            "d-MMM-yyyy h:m:s tt", "d-MMMM-yyyy h:m:s tt", "d-MMM-yy h:m:s tt", "d-MMMM-yy h:m:s tt",
            "d-MMM-yyyy H:m:s", "d-MMMM-yyyy H:m:s", "d-MMM-yy H:m:s", "d-MMMM-yy H:m:s",
        };

        private static readonly string[] DateFormat16Patterns = { "d-MMM yyyy", "d-MMMM yyyy" };

        private static readonly string[] DateFormat17Patterns = { "MMM-y", "MMMM-y" };

        private static readonly string[] MonthDayPatterns = { "MMM d yyyy", "MMMM d yyyy" };

        /// <summary>
        /// Parse a text of a day and a month without a year (e.g. <c>5-Jul</c> or <c>JAN 1</c>). The .NET parser takes
        /// a missing year from the system clock, so the method adds the year of the <paramref name="timeProvider"/> to
        /// the text.
        /// </summary>
        /// <param name="text">The text to parse.</param>
        /// <param name="patterns">Patterns of a day and a month, each followed by <c> yyyy</c>.</param>
        /// <param name="culture">The culture of the names of months. It has the Gregorian calendar.</param>
        /// <param name="style">The style of the parse.</param>
        /// <param name="timeProvider">The clock that gives the year.</param>
        /// <param name="date">The parsed date.</param>
        private static bool TryParseWithClockYear(string text, string[] patterns, CultureInfo culture, DateTimeStyles style, TimeProvider timeProvider, out DateTime date)
        {
            var year = CalculationRecorder.GetLocalNow(timeProvider).Year;
            Span<char> yearText = stackalloc char[11];
            year.TryFormat(yearText, out var yearLength, provider: CultureInfo.InvariantCulture);

            var length = text.Length + 1 + yearLength;
            Span<char> buffer = length <= 128 ? stackalloc char[128] : new char[length];
            text.AsSpan().CopyTo(buffer);
            buffer[text.Length] = ' ';
            yearText[..yearLength].CopyTo(buffer[(text.Length + 1)..]);
            return DateTime.TryParseExact(buffer[..length], patterns, culture, style, out date);
        }

        public static bool ToSerialDateTime(string text, CultureInfo culture, TimeProvider timeProvider, bool use1904DateSystem, out double serialDateTime)
        {
            serialDateTime = default;
            if (text.Length > MaxNumberTextLength)
                return false;

            // The date patterns and the names of the months depend on the locale.
            CalculationRecorder.Current?.LocaleIfDigit(text);

            return TryParseDate(text, culture, timeProvider, use1904DateSystem, hasTime: true, out serialDateTime) ||
                   TryParseTime(text, culture, out serialDateTime) ||
                   TryParseDateAndTime(text, culture, timeProvider, use1904DateSystem, out serialDateTime);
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
                if ((canEndWithTime && TryParseTime(second, culture, out var time) && TryParseDate(first, culture, timeProvider, use1904DateSystem, hasTime: false, out var date)) ||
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

            // Dates with two or three fields. The name of a month can have only letters.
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

            // Since format doesn't have a year, it uses the year of the clock
            // Format 16 'd-mmm'. The patterns have a literal '-', so skip the work for a text without it, e.g. for
            // each text cell of SUMIF.
            if (text.IndexOf('-') >= 0 && TryParseWithClockYear(text, DateFormat16Patterns, culture, dateStyle, timeProvider, out var dateFormat16))
            {
                return ToSerialDate(dateFormat16, out serialDateTime);
            }

            // Month and a number. In some cultures, the culture date parsing will interpret this pattern as MMM-dd, but
            // that depends on culture date patterns above. Use MMM and MMMM to encompass both abbreviation and full name.
            // Format 17 'mmm-yy'
            if (DateTime.TryParseExact(text, DateFormat17Patterns, culture, dateStyle, out var dateFormat17))
            {
                // After 2029, the last two digits of the year of the clock are this year.
                const int century = 100;
                dateFormat17 = DateTextParser.LimitTwoDigitYear(dateFormat17, text);
                if (dateFormat17.Year + century == CalculationRecorder.GetLocalNow(timeProvider).Year)
                    dateFormat17 = dateFormat17.AddYears(century);

                return ToSerialDate(dateFormat17, out serialDateTime);
            }

            // The name of a month and a day without a year, as Excel reads "JAN 1" or "DEC1" in en-US. As for
            // format 16, the parse uses the year of the clock. Only a text that starts with a letter can match.
            if (text.Length > 0 && char.IsLetter(text[0]) && TryParseWithClockYear(text, MonthDayPatterns, culture, dateStyle, timeProvider, out var monthDay))
            {
                return ToSerialDate(monthDay, out serialDateTime);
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
