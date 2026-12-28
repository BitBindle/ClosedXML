using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace ClosedXML.Excel.CalcEngine
{
    internal static class DateTimeParser
    {
        private const DateTimeStyles Style = DateTimeStyles.NoCurrentDateDefault | DateTimeStyles.AllowInnerWhite | DateTimeStyles.AllowTrailingWhite;

        // It's highly likely that Excel has its own database of culture specific patterns for parsing.
        // Excel has it's own parser (that accepts 1900-02-29 ^_^), never seems to parse name of a day,
        // values of hours can be up to 9999 and safely overflow...
        // Although for displaying, Excel takes a cue from region setting pattern, not so for parsing (at least
        // couldn't produce observable difference by changing setting of a culture in region dialogue).
        // .NET Core and .NET Framework also produce different patterns for GetAllDateTimePatterns.
        // This is not a perfect solution by any means, but best we can do in absence of knowledge
        // what patterns Excel uses for which cultures.
        // The key has the patterns, because two cultures with the same name are equal, but the caller can change the patterns.
        private static readonly ConcurrentDictionary<(CultureInfo Culture, string ShortDatePattern, string LongDatePattern), (string[] DatePatterns, string[] Patterns, string[] PatternsWithSeconds)> CultureSpecificPatterns = new();

        private static readonly string[] TimeOfDayPatterns = { "h:m tt", "h:m t", "h:m:s tt", "h:m:s t", "h tt" };

        // The hour can be without minutes, e.g. "6 PM" or "6 P". The single letter is only English.
        private static readonly string[] InvariantTimeOfDayPatterns = { "h:m tt", "h:m t", "h:m:s tt", "h:m:s t", "h tt", "h t" };

        /// <summary>
        /// Parse a date in one of the patterns of the culture.
        /// </summary>
        /// <param name="s">The text to parse.</param>
        /// <param name="culture">The culture of the patterns.</param>
        /// <param name="hasTime">Can the text have a time after the date?</param>
        /// <param name="date">The parsed date.</param>
        public static bool TryParseCultureDate(string s, CultureInfo culture, bool hasTime, out DateTime date)
        {
            var (datePatterns, dateTimePatterns, dateTimePatternsWithSeconds) = CultureSpecificPatterns.GetOrAdd((culture, culture.DateTimeFormat.ShortDatePattern, culture.DateTimeFormat.LongDatePattern), static key =>
            {
                var ci = key.Culture;

                // Patterns that look for exactly two MM/dd that aren't part of longer sequence of MMM/ddd.
                // The MM/dd matches only two digit month/day and date recognition should be more fuzzy, it
                // should recognize month/day even without leading zero. Many cultures return only MM/dd
                // (NOT M/d) on GetAllDateTimePatterns.
                const string leadingZeroMonthPattern = @"(?<!M)MM(?!M)";
                const string leadingZeroDayPattern = @"(?<!d)dd(?!d)";
                var shortDatePatterns = ci.DateTimeFormat.GetAllDateTimePatterns('d')
                    .Concat(ci.DateTimeFormat.GetAllDateTimePatterns('D'))
                    .Where(pattern => !pattern.Contains("dddd")) // It doesn't seem that Excel parser is capable of parsing day names in any culture
                    .Select(pattern => Regex.Replace(pattern, leadingZeroMonthPattern, "M")) // Recognize months even without leading zero
                    .Select(pattern => Regex.Replace(pattern, leadingZeroDayPattern, "d")) // Recognize days even without leading zero
                    // ISO8601 should be parseable in all cultures. Be more forgiving, M,d instead MM,dd. Year first with
                    // a slash (Excel en-US accepts '2011/1/15') isn't ambiguous either, so use a literal slash.
                    .Concat(new[] { "yyyy-M-d", "yyyy'/'M'/'d" })
                    .Distinct().ToArray();

                // Not sure about this, but reasonably close. Hours pattern is probably generated (e.g. 'as-IN' culture
                // has AM designator before hours in patterns, but Excel requires it to be at the end). There most likely
                // isn't a pattern to just use. Example: for en-US, Excel type coercion can transform "aug 10, 2022 14:10",
                // but every single format from CultureInfo.DateTimeFormat requires AM/PM. and two digits for minutes (thus
                // the input couldn't match in any format => excel has likely it's own logic, independent of region setting).
                // The patterns with 24 hours are first, because the text for AM and PM can be empty.
                var timePatterns = new[] { "H:m", "h:m tt", "h:m" };
                var patterns = shortDatePatterns.Concat(WithTime(shortDatePatterns, timePatterns)).Distinct().ToArray();

                // Excel reads a time with seconds alone (formats 19 and 21). The parse also reads it after a date.
                var secondsPatterns = new[] { "H:m:s", "h:m:s tt" };
                var patternsWithSeconds = patterns.Concat(WithTime(shortDatePatterns, secondsPatterns)).Distinct().ToArray();
                return (shortDatePatterns, patterns, patternsWithSeconds);

                static IEnumerable<string> WithTime(string[] datePatterns, string[] timePatterns) => datePatterns
                    .SelectMany(datePattern => timePatterns.Select(timePattern => FormattableString.Invariant($"{datePattern} {timePattern}")));
            });

            var patterns = !hasTime ? datePatterns
                : MayHaveDateWithSeconds(s, culture) ? dateTimePatternsWithSeconds
                : dateTimePatterns;
            return DateTime.TryParseExact(s, patterns, culture, Style, out date);
        }

        /// <summary>
        /// A date with a time with seconds has a white space between the date and the time, and two time
        /// separators. Other texts skip the patterns with seconds, because each pattern makes a failed parse slower.
        /// </summary>
        public static bool MayHaveDateWithSeconds(string s, CultureInfo culture)
        {
            var text = s.AsSpan().Trim();
            if (text.IndexOfAny(' ', '\t') < 0)
                return false;

            // A ':' in a pattern matches a ':' or the time separator of the culture.
            var separator = culture.DateTimeFormat.TimeSeparator;
            var other = separator.Length > 0 ? separator[0] : ':';
            var count = 0;
            foreach (var c in text)
            {
                if ((c == ':' || c == other) && ++count == 2)
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Is a letter or a sign directly after the last digit, e.g. in <c>1:30PM</c>? Excel does not read this text as a time.
        /// </summary>
        public static bool HasTextAfterLastDigit(string s)
        {
            var end = s.AsSpan().LastIndexOfAnyInRange('0', '9') + 1;
            return end < s.Length && !char.IsWhiteSpace(s[end]);
        }

        /// <summary>
        /// Does the text have the Dutch letters <c>a.m.</c> or <c>p.m.</c>? Excel does not read them, but .NET does.
        /// </summary>
        public static bool HasUnknownDayPeriod(string text, CultureInfo culture)
        {
            var format = culture.DateTimeFormat;
            return culture.TwoLetterISOLanguageName == "nl" && (HasDayPeriod(format.AMDesignator) || HasDayPeriod(format.PMDesignator));

            // A culture can have no text for AM or PM.
            bool HasDayPeriod(string designator) => designator.Length > 0 && text.Contains(designator, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Is a point the separator of a date in the culture? In Korean, .NET gives the separator with a space after the point.
        /// </summary>
        public static bool HasPointInDate(CultureInfo culture)
        {
            return culture.DateTimeFormat.DateSeparator == "." || culture.TwoLetterISOLanguageName == "ko";
        }

        /// <summary>
        /// Is a point in a time not a decimal separator, because a date can have points? The user can change the date separator in
        /// Windows. A point as the default separator of the culture then still has this effect. The recorded computer has English
        /// (Switzerland) and the changed separator <c>/</c>.
        /// </summary>
        public static bool HasPointOnlyInDate(CultureInfo culture)
        {
            return HasPointInDate(culture) || CultureInfo.GetCultureInfo(culture.Name).DateTimeFormat.DateSeparator == ".";
        }

        /// <summary>
        /// Parse a time with <c>AM</c> or <c>PM</c>. A space must be before these letters. A decimal separator can be after them,
        /// e.g. <c>6 pm.</c> The point can also be there if it is the separator of a date, e.g. in German.
        /// </summary>
        public static bool TryParseTimeOfDay(string s, CultureInfo c, out DateTime timeOfDay)
        {
            timeOfDay = default;
            if (HasTextAfterLastDigit(s))
                return false;

            var text = s.AsSpan().TrimEnd();

            // Without a text for AM and PM, the patterns also accept "1:30" and "1".
            var hasDayPeriods = c.DateTimeFormat.AMDesignator.Length > 0 && c.DateTimeFormat.PMDesignator.Length > 0;
            if (hasDayPeriods && DateTime.TryParseExact(text, TimeOfDayPatterns, c, Style, out timeOfDay))
                return true;

            // Some languages have a point in their own letters, e.g. "p. m.".
            var decimalSeparator = c.NumberFormat.NumberDecimalSeparator;
            if (text.EndsWith(decimalSeparator))
                text = text[..^decimalSeparator.Length].TrimEnd();
            else if (text.EndsWith('.') && HasPointInDate(c))
                text = text[..^1].TrimEnd();

            // .NET reads the single letter "A" or "P" only as a capital letter.
            Span<char> upperText = stackalloc char[text.Length];
            text.ToUpperInvariant(upperText);
            return DateTime.TryParseExact(upperText, InvariantTimeOfDayPatterns, CultureInfo.InvariantCulture, Style, out timeOfDay);
        }
    }
}
