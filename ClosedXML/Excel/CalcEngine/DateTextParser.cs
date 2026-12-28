using System;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace ClosedXML.Excel.CalcEngine;

/// <summary>
/// Parse a date with two or three fields for the conversion of a text to a number, e.g. <c>1/2</c>, <c>1jan5</c> or
/// <c>1 sep, 2020</c>. A field is a number or the name of a month. The rules are from the project DnaCalc (MIT license), which
/// found them with recorded results of Excel. See THIRD-PARTY-NOTICES.md.
/// </summary>
internal static class DateTextParser
{
    private const int MaxFields = 3;

    /// <summary>
    /// The first and the last year for a text with two digits.
    /// </summary>
    private const int FirstTwoDigitYear = 1930;
    private const int LastTwoDigitYear = 2029;

    /// <summary>
    /// The count of the forms of a name in <see cref="MonthNames"/>.
    /// </summary>
    private const int NameForms = 4;

    /// <summary>
    /// The names of the months. The properties of a culture copy an array, and a criterion of <c>COUNTIF</c> calls the parser for
    /// each cell with a text.
    /// </summary>
    private static readonly ConditionalWeakTable<DateTimeFormatInfo, string[]> MonthNames = new();

    /// <summary>
    /// The order of the numbers in the short date of the culture.
    /// </summary>
    private enum FieldOrder
    {
        YearMonthDay,
        MonthDayYear,
        DayMonthYear
    }

    /// <summary>
    /// A field of a date.
    /// </summary>
    /// <param name="Value">The number, or the number of the month from 1 to 12.</param>
    /// <param name="Length">The count of digits. It is 0 for the name of a month.</param>
    /// <param name="Separator">The character after the field: a slash, a hyphen, a comma or a space. It is <c>'\0'</c> without a character.</param>
    private readonly record struct Field(int Value, int Length, char Separator)
    {
        internal bool IsMonthName => Length == 0;

        /// <summary>
        /// Can the number be a day or a month? They have at most two digits.
        /// </summary>
        internal bool IsShort => Length is 1 or 2;
    }

    /// <summary>
    /// Parse a date. A date without a year has the year of the clock.
    /// </summary>
    /// <param name="text">The text to parse.</param>
    /// <param name="culture">The culture of the names of the months and of the order of the numbers.</param>
    /// <param name="timeProvider">The clock that gives the year.</param>
    /// <param name="date">The parsed date. The day exists, but the date can be before the first date of Excel.</param>
    public static bool TryParse(ReadOnlySpan<char> text, CultureInfo culture, TimeProvider timeProvider, out (int Year, int Month, int Day) date)
    {
        date = default;
        Span<Field> fields = stackalloc Field[MaxFields];
        var count = ReadFields(text.Trim(' '), culture, fields, out var hasPoint, out var hasSpaces);
        if (count < 2)
            return false;

        fields = fields[..count];
        var order = GetOrder(culture);
        var hasMonthName = false;
        foreach (var field in fields)
            hasMonthName |= field.IsMonthName;

        if (!hasMonthName)
        {
            // In some languages, a point is also the separator of a time.
            if (hasPoint && culture.DateTimeFormat.TimeSeparator == ".")
                return false;

            // Excel does not read "1 -1/2" as a date.
            return count == 3
                ? !hasSpaces && TryGetNumericDate(fields, order, out date)
                : TryGetNumericDateOfTwoFields(fields, order, timeProvider, out date);
        }

        return TryGetDateWithMonthName(fields, order, LocalNumberText.IsEastAsian(culture), timeProvider, out date);
    }

    /// <summary>
    /// Has the text only a day and the name of a month after it, e.g. <c>5 Jan</c>?
    /// </summary>
    internal static bool IsDayWithMonthName(ReadOnlySpan<char> text, CultureInfo culture)
    {
        Span<Field> fields = stackalloc Field[MaxFields];
        return ReadFields(text.Trim(' '), culture, fields, out _, out _) == 2 && !fields[0].IsMonthName && fields[1].IsMonthName;
    }

    private static bool TryGetNumericDate(ReadOnlySpan<Field> fields, FieldOrder order, out (int Year, int Month, int Day) date)
    {
        date = default;
        if (!IsNumericSeparator(fields[0].Separator) || !IsNumericSeparator(fields[1].Separator))
            return false;

        // A first number of more than two digits is a year.
        if (!fields[0].IsShort)
            order = FieldOrder.YearMonthDay;

        var (year, month, day) = order switch
        {
            FieldOrder.YearMonthDay => (fields[0], fields[1], fields[2]),
            FieldOrder.MonthDayYear => (fields[2], fields[0], fields[1]),
            _ => (fields[2], fields[1], fields[0])
        };

        return month.IsShort && day.IsShort && TryCreate(GetYear(year), month.Value, day.Value, out date);
    }

    /// <summary>
    /// Two numbers are a month and a day in the order of the culture, or a month and a year. If the year is first in the
    /// culture, the numbers can also be a day and a month in the other order.
    /// </summary>
    private static bool TryGetNumericDateOfTwoFields(ReadOnlySpan<Field> fields, FieldOrder order, TimeProvider timeProvider, out (int Year, int Month, int Day) date)
    {
        date = default;
        var (first, second) = (fields[0], fields[1]);
        if (!IsNumericSeparator(first.Separator))
            return false;

        if (first.IsShort && second.IsShort)
        {
            var clockYear = GetClockYear(timeProvider);
            var (month, day) = order == FieldOrder.DayMonthYear ? (second, first) : (first, second);
            if (TryCreate(clockYear, month.Value, day.Value, out date))
                return true;

            if (order == FieldOrder.YearMonthDay && TryCreate(clockYear, day.Value, month.Value, out date))
                return true;
        }

        // A single 0 is not the year 2000, but it is in a culture with the month first.
        var (yearField, monthField) = order == FieldOrder.YearMonthDay ? (first, second) : (second, first);
        return monthField.IsShort &&
               (yearField.Value != 0 || order == FieldOrder.MonthDayYear) &&
               TryCreate(GetYear(yearField), monthField.Value, 1, out date);
    }

    private static bool TryGetDateWithMonthName(ReadOnlySpan<Field> fields, FieldOrder order, bool isEastAsian, TimeProvider timeProvider, out (int Year, int Month, int Day) date)
    {
        date = default;
        var (first, second) = (fields[0], fields[1]);

        // Excel accepts "2, Feb/2001", but not "2, Feb 2001" and "Feb, 2001".
        if (first.Separator == ',' && (fields.Length == 2 || second.Separator is not ('/' or '-' or ',')))
            return false;

        if (first.IsMonthName)
        {
            if (second.IsMonthName)
                return false;

            if (fields.Length == 3)
            {
                // The East Asian languages have the year first, but Excel accepts "Jan 1, 2026".
                return (order == FieldOrder.MonthDayYear || isEastAsian) && second.Separator != ' ' && second.IsShort && !fields[2].IsMonthName &&
                       TryCreate(GetYear(fields[2]), first.Value, second.Value, out date);
            }

            if (!second.IsShort)
                return TryCreate(second.Value, first.Value, 1, out date);

            // The number is a day, or else a year. If the day is first in the culture, the number is always a year.
            var clockYear = GetClockYear(timeProvider);
            if (order != FieldOrder.DayMonthYear && TryCreate(clockYear, first.Value, second.Value, out date))
                return true;

            // After 2029, the last two digits of the year of the clock are this year.
            var secondYear = second.Value == clockYear % 100 ? clockYear : GetYear(second);
            return TryCreate(secondYear, first.Value, 1, out date);
        }

        if (!first.IsShort || !second.IsMonthName || (fields.Length == 3 && fields[2].IsMonthName))
            return false;

        // Excel accepts "1 Jan, 2020" only if the month is not before the day. The other languages with the year first accept it.
        if (second.Separator == ',' && (order == FieldOrder.MonthDayYear || (isEastAsian && order == FieldOrder.YearMonthDay)))
            return false;

        var year = fields.Length == 3 ? GetYear(fields[2]) : GetClockYear(timeProvider);
        return TryCreate(year, second.Value, first.Value, out date);
    }

    /// <summary>
    /// Read the fields and the separators after them.
    /// </summary>
    /// <returns>The count of the fields, or 0 if the text is not a date.</returns>
    private static int ReadFields(ReadOnlySpan<char> text, CultureInfo culture, Span<Field> fields, out bool hasPoint, out bool hasSpaces)
    {
        hasPoint = false;
        hasSpaces = text.Contains(' ');
        var count = 0;
        while (!text.IsEmpty)
        {
            if (count == fields.Length)
                return 0;

            int digitCount;
            if (TryReadMonthName(text, culture, out var value, out var length))
            {
                digitCount = 0;
            }
            else if (char.IsAsciiDigit(text[0]))
            {
                // A year has at most four digits.
                const int maxDigits = 4;
                length = text.IndexOfAnyExceptInRange('0', '9') is >= 0 and var end ? end : text.Length;
                if (length > maxDigits)
                    return 0;

                digitCount = length;
                value = int.Parse(text[..length], NumberStyles.None, CultureInfo.InvariantCulture);
            }
            else
            {
                length = 0;
                while (length < text.Length && char.IsLetter(text[length]))
                    length++;

                digitCount = 0;
                value = GetMonth(text[..length], culture);
                if (value == 0)
                    return 0;
            }

            text = text[length..];
            if (!TryReadSeparator(ref text, culture, out var separator, ref hasPoint))
                return 0;

            fields[count++] = new Field(value, digitCount, separator);
        }

        return count;
    }

    /// <summary>
    /// Read the separator between two fields. Spaces can be around it. A comma needs a space after it.
    /// </summary>
    private static bool TryReadSeparator(ref ReadOnlySpan<char> text, CultureInfo culture, out char separator, ref bool hasPoint)
    {
        separator = '\0';
        if (text.IsEmpty)
            return true;

        var rest = text.TrimStart(' ');
        if (rest.Length < text.Length)
            separator = ' ';

        if (rest[0] is '/' or '-' or ',' || (rest[0] == '.' && DateTimeParser.HasPointInDate(culture)))
        {
            separator = rest[0] == '.' ? '/' : rest[0];
            hasPoint |= rest[0] == '.';
            var isComma = separator == ',';
            text = rest[1..].TrimStart(' ');

            // No field is after the separator, or the comma has no space after it.
            return !text.IsEmpty && (!isComma || rest[1] == ' ');
        }

        text = rest;
        return true;
    }

    /// <summary>
    /// Read the complete name of a month. The name can have a point (<c>mar.</c> in Portuguese), a space and a digit (<c>tháng 3</c>
    /// in Vietnamese), or a combining mark (Hindi). A culture can have a number as the short name, but the parser reads it as a number.
    /// </summary>
    /// <returns>Does the text start with such a name? The longest name is the result.</returns>
    private static bool TryReadMonthName(ReadOnlySpan<char> text, CultureInfo culture, out int month, out int length)
    {
        month = 0;
        length = 0;
        var names = GetMonthNames(culture);
        for (var i = 0; i < names.Length; ++i)
        {
            if (!CanHaveSameStart(names[i], text))
                continue;

            if (culture.CompareInfo.IsPrefix(text, names[i], CompareOptions.IgnoreCase, out var nameLength) && nameLength > length && !ContinuesName(text, nameLength))
            {
                month = GetMonth(i);
                length = nameLength;
            }
        }

        return month != 0;

        // The next digit can belong to the name of a different month, e.g. the text "tháng 15".
        static bool ContinuesName(ReadOnlySpan<char> text, int length) =>
            length < text.Length && (char.IsAsciiDigit(text[length - 1]) ? char.IsAsciiDigit(text[length]) : char.IsLetter(text[length - 1]) && char.IsLetter(text[length]));
    }

    /// <summary>
    /// Get the number of a month from the start of its name. It needs three letters or more, e.g. <c>sept</c>. The short name of the
    /// culture can also be without its point.
    /// </summary>
    /// <returns>
    /// The number, or 0 if no month has the name. It is also 0 for the start of more than one name. For example, each month in
    /// Vietnamese starts with <c>tháng</c>.
    /// </returns>
    private static int GetMonth(ReadOnlySpan<char> name, CultureInfo culture)
    {
        const int minLength = 3;
        if (name.IsEmpty)
            return 0;

        var names = GetMonthNames(culture);
        var compareInfo = culture.CompareInfo;
        var result = 0;
        var isAmbiguous = false;

        // Thai accepts the full name and the short name of an English month, but not a different start of the name, e.g. "Sept".
        var isThai = culture.TwoLetterISOLanguageName == "th";
        for (var i = 0; i < names.Length; i += NameForms)
        {
            var month = GetMonth(i);
            var forms = names.AsSpan(i, NameForms);
            var abbreviation = forms[1].AsSpan().TrimEnd('.');
            if (CanHaveSameStart(abbreviation, name) && compareInfo.Compare(abbreviation, name, CompareOptions.IgnoreCase) == 0)
                return month;

            if (name.Length >= minLength && !(isThai && i >= 12 * NameForms) && (IsStart(forms[0], name) || IsStart(forms[2], name)))
            {
                isAmbiguous = result != 0;
                result = month;
            }
        }

        return isAmbiguous ? 0 : result;

        bool IsStart(string fullName, ReadOnlySpan<char> name) =>
            CanHaveSameStart(fullName, name) && compareInfo.IsPrefix(fullName, name, CompareOptions.IgnoreCase);
    }

    /// <summary>
    /// Get the number of the month from the index in <see cref="GetMonthNames"/>.
    /// </summary>
    private static int GetMonth(int index) => (index / NameForms % 12) + 1;

    /// <summary>
    /// Get the forms of the names of all months. Each month has <see cref="NameForms"/> items: the name, the short name, and both in
    /// the form for a date with a day. This form can have a different start, e.g. <c>de març</c> in Catalan. A form is empty, if it
    /// has only ASCII digits. The East Asian languages and Thai also have the English names.
    /// </summary>
    private static string[] GetMonthNames(CultureInfo culture)
    {
        var hasEnglishNames = LocalNumberText.IsEastAsian(culture) || culture.TwoLetterISOLanguageName == "th";

        // The names of the other formats can change.
        var format = culture.DateTimeFormat;
        if (!format.IsReadOnly)
            return CreateAll(format, hasEnglishNames);

        return hasEnglishNames
            ? MonthNames.GetValue(format, static x => CreateAll(x, hasEnglishNames: true))
            : MonthNames.GetValue(format, Create);

        static string[] CreateAll(DateTimeFormatInfo format, bool hasEnglishNames) =>
            hasEnglishNames ? [.. Create(format), .. Create(DateTimeFormatInfo.InvariantInfo)] : Create(format);

        static string[] Create(DateTimeFormatInfo format)
        {
            var names = new string[12 * NameForms];
            string[][] forms = [format.MonthNames, format.AbbreviatedMonthNames, format.MonthGenitiveNames, format.AbbreviatedMonthGenitiveNames];
            for (var i = 0; i < names.Length; ++i)
            {
                var name = forms[i % NameForms][i / NameForms];
                names[i] = name.AsSpan().ContainsAnyExceptInRange('0', '9') ? name : string.Empty;
            }

            return names;
        }
    }

    /// <summary>
    /// A fast check before the slow comparison of the culture. Two different ASCII letters are not equal in a culture. The letter
    /// I is an exception, because Turkish has two of them. An ASCII digit is a number, but the comparison gives the same value to a
    /// digit of a different script, e.g. a Tibetan one.
    /// </summary>
    private static bool CanHaveSameStart(ReadOnlySpan<char> monthName, ReadOnlySpan<char> name)
    {
        if (monthName.IsEmpty)
            return false;

        var (first, second) = (char.ToUpperInvariant(monthName[0]), char.ToUpperInvariant(name[0]));
        if (char.IsAsciiDigit(first) || char.IsAsciiDigit(second))
            return first == second;

        return first == second || !char.IsAscii(first) || !char.IsAscii(second) || first == 'I' || second == 'I';
    }

    private static FieldOrder GetOrder(CultureInfo culture)
    {
        var pattern = culture.DateTimeFormat.ShortDatePattern;
        var year = pattern.IndexOf('y');
        var month = pattern.IndexOf('M');
        var day = pattern.IndexOf('d');
        if (year < month && year < day)
            return FieldOrder.YearMonthDay;

        return month < day ? FieldOrder.MonthDayYear : FieldOrder.DayMonthYear;
    }

    /// <summary>
    /// Get the year of a number. A number with one or two digits is a year from 1930 to 2029.
    /// </summary>
    private static int GetYear(Field field) => field.IsShort ? GetTwoDigitYear(field.Value) : field.Value;

    private static int GetTwoDigitYear(int year)
    {
        const int century = 1900;
        year += century;
        return year < FirstTwoDigitYear ? year + 100 : year;
    }

    /// <summary>
    /// Change the year of a date that a different parser read. The parser of .NET has other years for two digits than Excel, for
    /// example 2035 for <c>1/2/35</c>.
    /// </summary>
    /// <param name="date">The parsed date.</param>
    /// <param name="text">The text of the date. It has a year.</param>
    internal static DateTime LimitTwoDigitYear(DateTime date, ReadOnlySpan<char> text)
    {
        if (date.Year is >= FirstTwoDigitYear and <= LastTwoDigitYear)
            return date;

        const int maxYearLength = 4;
        Span<char> year = stackalloc char[maxYearLength];
        date.Year.TryFormat(year, out var length, provider: CultureInfo.InvariantCulture);

        // A text with all digits of the year does not have a year with two digits.
        return text.IndexOf(year[..length]) >= 0 ? date : date.AddYears(GetTwoDigitYear(date.Year % 100) - date.Year);
    }

    internal static int GetClockYear(TimeProvider timeProvider) => CalculationRecorder.GetLocalNow(timeProvider).Year;

    private static bool IsNumericSeparator(char separator) => separator is '/' or '-';

    private static bool TryCreate(int year, int month, int day, out (int Year, int Month, int Day) date)
    {
        date = (year, month, day);
        return year is >= 1 and <= 9999 &&
               month is >= 1 and <= 12 &&
               day >= 1 &&
               (day <= DateTime.DaysInMonth(year, month) || IsNonexistentDay(date));
    }

    /// <summary>
    /// Is the date 1900-02-29? This day does not exist, but Excel has it in the 1900 date system.
    /// </summary>
    internal static bool IsNonexistentDay((int Year, int Month, int Day) date) => date == (1900, 2, 29);
}
