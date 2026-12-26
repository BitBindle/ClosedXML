using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;

namespace ClosedXML.Extensions
{
    internal static class CultureInfoExtensions
    {
        /// <summary>
        /// The Gregorian copies of the cultures that can't change. The key is the object of the culture, because two cultures with
        /// different settings can be equal.
        /// </summary>
        private static readonly ConditionalWeakTable<CultureInfo, CultureInfo> GregorianCultures = new();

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
            return culture.IsReadOnly ? GregorianCultures.GetValue(culture, Create) : Create(culture);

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
    }
}
