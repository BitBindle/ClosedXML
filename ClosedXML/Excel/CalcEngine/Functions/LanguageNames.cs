using System;
using System.Collections.Frozen;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelNumberFormat;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// The names of months and days that Excel writes for a language in a number format, e.g. <c>[$-407]mmm</c>. The class also has
/// the texts for the morning and the afternoon. .NET has other names for many languages. The names are the recorded results of
/// Excel in the project DnaCalc. The file <c>THIRD-PARTY-NOTICES.md</c> has its license.
/// </summary>
internal static partial class LanguageNames
{
    private static readonly Lazy<(FrozenDictionary<int, CultureInfo> ById, FrozenDictionary<string, CultureInfo> ByName)> Cultures = new(ReadCultures, LazyThreadSafetyMode.ExecutionAndPublication);

    /// <summary>
    /// Get the resolver that the library for number formats needs for the names.
    /// </summary>
    /// <returns>The resolver, or null if the library must use its own names.</returns>
    internal static LocaleCultureResolver? GetResolver(string format)
    {
        var hasLanguage = false;
        for (var start = format.IndexOf("[$", StringComparison.Ordinal); start >= 0; start = format.IndexOf("[$", start + 1, StringComparison.Ordinal))
        {
            var end = format.IndexOf(']', start);
            if (end < 0)
                break;

            var token = format.AsSpan(start, end - start);
            var hyphen = token.IndexOf('-');
            if (hyphen < 0)
                continue;

            // The third byte of the language id is a calendar. The calendar 1 has the same names as an id without a calendar. The
            // library has the names for the other calendars.
            const int otherCalendars = 0x7E0000;
            hasLanguage = true;
            if (int.TryParse(token[(hyphen + 1)..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var id) && (id & otherCalendars) != 0)
                return null;
        }

        return hasLanguage ? Resolve : null;
    }

    /// <summary>
    /// Does the token of a number format have the years of the Japanese eras? They are for the language of Japan, or for the
    /// calendar 3 with each language.
    /// </summary>
    internal static bool IsJapanese(ReadOnlySpan<char> token)
    {
        const int japanese = 0x411;
        const int languageBits = 0xFFFFFF;
        const int calendarBits = 0x7F0000;
        const int eraCalendar = 0x030000;
        return token.StartsWith("$") &&
               int.TryParse(token[(token.IndexOf('-') + 1)..], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var id) &&
               ((id & languageBits) == japanese || (id & calendarBits) == eraCalendar);
    }

    /// <summary>
    /// Get the culture with the names of Excel.
    /// </summary>
    /// <param name="id">The Windows id of the language, or 0.</param>
    /// <param name="name">The name of the language, or null. A short name can also be an id, e.g. <c>de</c>.</param>
    /// <param name="culture">The culture of the calculation.</param>
    /// <returns>The culture, or null for a language that the table does not have.</returns>
    private static CultureInfo? Resolve(int id, string? name, CultureInfo culture)
    {
        // Excel was asked for all ids below this one.
        const int endOfKnownIds = 0x8000;
        if (name is not null && Cultures.Value.ByName.TryGetValue(name, out var result))
            return result;

        if (id is 0 or >= endOfKnownIds)
            return null;

        // Excel uses the names of the user for an id without a language.
        return Cultures.Value.ById.GetValueOrDefault(id, culture);
    }

    private static (FrozenDictionary<int, CultureInfo> ById, FrozenDictionary<string, CultureInfo> ByName) ReadCultures()
    {
        var lists = new List<string[]>();
        foreach (var line in Lists.AsSpan().EnumerateLines())
            lists.Add(Regex.Unescape(line.ToString()).Split('|'));

        var byId = new Dictionary<int, CultureInfo>();
        var byName = new Dictionary<string, CultureInfo>(StringComparer.OrdinalIgnoreCase);
        foreach (var line in Languages.AsSpan().EnumerateLines())
        {
            var fields = line.ToString().Split(';');
            var culture = CreateCulture(GetList(1), GetList(2), GetList(3), GetList(4), Regex.Unescape(fields[5]).Split('|'));
            foreach (var key in fields[0].Split(','))
            {
                // A name starts with a lower case letter, e.g. "de". An id has only digits and upper case letters, e.g. "DE".
                if (char.IsAsciiLetterLower(key[0]))
                    byName.Add(key, culture);
                else
                    byId.Add(int.Parse(key, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture), culture);
            }

            string[] GetList(int index) => lists[int.Parse(fields[index], CultureInfo.InvariantCulture)];
        }

        return (byId.ToFrozenDictionary(), byName.ToFrozenDictionary(StringComparer.OrdinalIgnoreCase));
    }

    private static CultureInfo CreateCulture(string[] months, string[] shortMonths, string[] days, string[] shortDays, string[] designators)
    {
        var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        var format = culture.DateTimeFormat;

        // .NET needs a month 13 for some calendars.
        format.MonthNames = format.MonthGenitiveNames = [.. months, string.Empty];
        format.AbbreviatedMonthNames = format.AbbreviatedMonthGenitiveNames = [.. shortMonths, string.Empty];
        format.DayNames = days;
        format.AbbreviatedDayNames = shortDays;
        (format.AMDesignator, format.PMDesignator) = (designators[0], designators[1]);
        return CultureInfo.ReadOnly(culture);
    }
}
