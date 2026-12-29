using System;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;

namespace ClosedXML.Extensions
{
    internal static class CultureInfoExtensions
    {
        /// <summary>
        /// The Gregorian copies of the cultures that can't change. A copy also can't change, because other caches need this.
        /// The key is the object of the culture, because two cultures with
        /// different settings can be equal.
        /// </summary>
        private static readonly ConditionalWeakTable<CultureInfo, CultureInfo> GregorianCultures = new();

        /// <summary>
        /// The copies of the cultures that can't change, with a colon in a time. A copy also can't change, because other caches need this.
        /// </summary>
        private static readonly ConditionalWeakTable<CultureInfo, CultureInfo> ColonCultures = new();

        /// <summary>
        /// Get the culture with a colon as the separator of a time. Excel reads only this separator in a text. Some cultures of .NET have
        /// a different one, e.g. the culture <c>fi-FI</c> has a point.
        /// </summary>
        /// <param name="culture">The culture of the text.</param>
        /// <param name="text">The text to read. Without a separator, the text is not a time, so the culture does not change.</param>
        internal static CultureInfo WithColonInTime(this CultureInfo culture, ReadOnlySpan<char> text)
        {
            const string colon = ":";
            var timeSeparator = culture.DateTimeFormat.TimeSeparator;
            if (timeSeparator == colon || (!text.Contains(':') && !text.Contains(timeSeparator, StringComparison.Ordinal)))
                return culture;

            // The settings of the other cultures can change after the copy.
            return culture.IsReadOnly ? ColonCultures.GetValue(culture, static x => ToReadOnly(Create(x))) : Create(culture);

            static CultureInfo Create(CultureInfo culture)
            {
                var colonCulture = (CultureInfo)culture.Clone();
                var format = colonCulture.DateTimeFormat;
                var separator = format.TimeSeparator;
                format.TimeSeparator = colon;
                if (separator.Length > 0)
                {
                    format.ShortTimePattern = format.ShortTimePattern.Replace(separator, colon);
                    format.LongTimePattern = format.LongTimePattern.Replace(separator, colon);
                }

                return colonCulture;
            }
        }

        /// <summary>
        /// Get the culture with the Gregorian calendar. Excel uses this calendar in each language, for the year of a text and
        /// for the name of a month. Some cultures of .NET have a different calendar, e.g. the culture <c>th-TH</c> has the
        /// Buddhist calendar. .NET sets the date patterns, the date separator and the names of the months and the days again for
        /// the new calendar. So the copy does not have the custom values of the caller for them.
        /// </summary>
        internal static CultureInfo WithGregorianCalendar(this CultureInfo culture)
        {
            if (culture.DateTimeFormat.Calendar is GregorianCalendar)
                return culture;

            // The settings of the other cultures can change after the copy.
            return culture.IsReadOnly ? GregorianCultures.GetValue(culture, static x => ToReadOnly(Create(x))) : Create(culture);

            static CultureInfo Create(CultureInfo culture)
            {
                // A culture accepts only its optional calendars.
                var calendar = culture.OptionalCalendars.OfType<GregorianCalendar>().FirstOrDefault();
                if (calendar is null)
                    return culture;

                var gregorianCulture = (CultureInfo)culture.Clone();
                gregorianCulture.DateTimeFormat.Calendar = calendar;
                return gregorianCulture;
            }
        }

        private static CultureInfo ToReadOnly(CultureInfo culture)
        {
            // .NET does not do this for the format of a culture without a region, e.g. "fi".
            if (!culture.IsReadOnly)
                culture.DateTimeFormat = DateTimeFormatInfo.ReadOnly(culture.DateTimeFormat);

            return CultureInfo.ReadOnly(culture);
        }
    }
}
