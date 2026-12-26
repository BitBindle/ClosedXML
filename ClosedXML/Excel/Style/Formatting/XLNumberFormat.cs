using System;
using System.Text.RegularExpressions;
using static ClosedXML.Excel.XLPredefinedFormat.DateTime;

namespace ClosedXML.Excel;

/// <summary>
/// A strongly typed number format.
/// </summary>
internal readonly partial record struct XLNumberFormat : IEquatable<string>
{
    private readonly string _format;

    internal XLNumberFormat(string format)
    {
        _format = format ?? throw new ArgumentNullException(nameof(format));
    }

    public string Format => _format;

    public static implicit operator string(XLNumberFormat value) => value._format;

    /// <summary>
    /// Is a number format a general number format?
    /// </summary>
    internal bool IsGeneralFormat()
    {
        // General format is an empty string.
        return _format.Length == 0;
    }

    internal static XLNumberFormat Parse(string formatCode)
    {
        // Format code was originally just a string and not checked, so keep the same semantic for now.
        return new XLNumberFormat(formatCode);
    }

    public bool Equals(string? other)
    {
        return other == _format;
    }

    internal XLDataType GetNumberDataType()
    {
        if (XLPredefinedFormat.NumberFormatIds.TryGetValue(this, out var formatId))
        {
            if (IsTimeOnlyFormat(formatId))
                return XLDataType.TimeSpan;

            if (IsDateTimeFormat(formatId))
                return XLDataType.DateTime;

            return XLDataType.Number;
        }

        if (!string.IsNullOrWhiteSpace(_format))
        {
            var dataType = GetDataTypeFromFormat();
            return dataType ?? XLDataType.Number;
        }

        return XLDataType.Number;
    }

    /// <summary>
    /// Does the format show a time or an elapsed time (for example <c>[h]:mm</c>), but no day, month name or year? The elapsed time
    /// can be in each section of the format, but <see cref="GetNumberDataType"/> uses the first section with a value.
    /// </summary>
    internal bool HasTimeWithoutDate()
    {
        return (GetNumberDataType() == XLDataType.TimeSpan || ElapsedTimeRegex().IsMatch(_format)) && !DateRegex().IsMatch(_format);
    }

    // Each regex skips a text in quotation marks and the character after a backslash, an underscore or an asterisk.
    [GeneratedRegex("""\A([^"\\_*\[]|"[^"]*"|[\\_*].|\[(?!(h+|m+|s+)\]))*\[(h+|m+|s+)\]""", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline | RegexOptions.ExplicitCapture)]
    private static partial Regex ElapsedTimeRegex();

    [GeneratedRegex("""\A((?!mmm)[^"\\_*\[dy]|"[^"]*"|[\\_*].|\[[^\]]*\])*(d|y|mmm)""", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Singleline | RegexOptions.ExplicitCapture)]
    private static partial Regex DateRegex();

    private static bool IsDateTimeFormat(int numberFormatId)
    {
        return (XLPredefinedFormat.DateTime)numberFormatId is
            DayMonthYear4WithSlashes or
            DayMonthAbbrYear2WithDashes or
            DayMonthAbbrWithDash or
            MonthDayYear4WithDashesHour24Minutes;
    }

    private static bool IsTimeOnlyFormat(int numberFormatId)
    {
        return (XLPredefinedFormat.DateTime)numberFormatId is
            Hour12MinutesAmPm or
            Hour12MinutesSecondsAmPm or
            Hour24Minutes or
            Hour24MinutesSeconds or
            MinutesSeconds or
            Hour12MinutesSeconds or
            MinutesSecondsMillis1;
    }

    private XLDataType? GetDataTypeFromFormat()
    {
        var length = _format.Length;
        var f = _format.ToLowerInvariant();
        for (var i = 0; i < length; i++)
        {
            var c = f[i];
            if (c == '"')
            {
                i = f.IndexOf('"', i + 1);
                if (i == -1)
                    return null;
            }
            else if (c is '\\' or '_' or '*')
            {
                // The next character is a text, a width or a fill character.
                i++;
            }
            else if (c == '[')
            {
                // #1742 We need to skip locale prefixes in DateTime formats [...]
                var start = i + 1;
                i = f.IndexOf(']', start);
                if (i == -1)
                    return null;

                // A format with an elapsed time, for example [h]:mm, is a duration, unless it also has a date.
                if (IsElapsedTime(f.AsSpan(start, i - start)))
                    return DateRegex().IsMatch(_format) ? XLDataType.DateTime : XLDataType.TimeSpan;
            }
            else if (c is '0' or '#' or '?')
                return XLDataType.Number;
            else if (c is 'y' or 'd')
                return XLDataType.DateTime;
            else if (c is 'h' or 's')
                return XLDataType.TimeSpan;
            else if (c == 'm')
            {
                // Excel treats "m" immediately after "hh" or "h" or immediately before "ss" or "s" as minutes, otherwise as a month value
                // We can ignore the "hh" or "h" prefixes as these would have been detected by the preceding condition above.
                // So we just need to make sure any 'm' is followed immediately by "ss" or "s" (excluding placeholders) to detect a timespan value
                for (var j = i + 1; j < length; j++)
                {
                    switch (f[j])
                    {
                        case '\\' or '_' or '*':
                            j++;
                            continue;
                        case '"':
                            j = f.IndexOf('"', j + 1);
                            if (j == -1)
                                return XLDataType.DateTime;
                            continue;
                        case 'm':
                            continue;
                        case 's':
                            return XLDataType.TimeSpan;
                        case >= 'a' and <= 'z':
                        case >= '0' and <= '9':
                            return XLDataType.DateTime;
                    }
                }
                return XLDataType.DateTime;
            }
        }
        return null;

        static bool IsElapsedTime(ReadOnlySpan<char> text)
        {
            return text is ['h' or 'm' or 's', ..] && !text.ContainsAnyExcept(text[0]);
        }
    }
}
