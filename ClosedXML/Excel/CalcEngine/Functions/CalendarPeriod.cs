using System;
using System.Linq;
using static ClosedXML.Excel.CalcEngine.Functions.DateAndTime;

namespace ClosedXML.Excel.CalcEngine.Functions;

/// <summary>
/// A step of a timeline that is a month, a quarter, a half year or a number of years. Its number of days changes.
/// </summary>
/// <remarks>
/// The rules that select the period are from the project DnaCalc, see <c>THIRD-PARTY-NOTICES.md</c>. DnaCalc found them with
/// recorded results of Excel.
/// </remarks>
internal readonly record struct CalendarPeriod(int Months)
{
    /// <summary>
    /// The last date of Excel, 9999-12-31, as a serial date of the 1900 date system.
    /// </summary>
    private const double LastDate = 2958465;

    private const double SecondsPerDay = 86400;

    private double UsualDays => Months switch
    {
        1 => 30.5,
        3 => 91,
        6 => 183,
        _ => 365 * (Months / 12) + Months / 48,
    };

    /// <summary>
    /// Get the calendar period that has approximately the length of the step.
    /// </summary>
    /// <returns><c>null</c> if the step is a number of days.</returns>
    internal static CalendarPeriod? Find(CalcContext ctx, TimelineStep step, double[] times, double[] intervals)
    {
        if (times[0] < 0 || times[^1] > LastDate - ctx.DateSystemOffset)
            return null;

        var years = Math.Round(step.Length / 365, MidpointRounding.AwayFromZero);
        if (years is >= 1 and <= 100 && new CalendarPeriod((int)years * 12) is var yearly && yearly.IsNear(step.Length, step.BinWidth, 2 + Math.ILogB(years)))
            return yearly;

        // The bin of the step can contain the length of a period, although the step is shorter.
        var (minimum, maximum) = (intervals.Min(), intervals.Max());
        var binWidth = step.BinWidth;
        if (binWidth == 0 && minimum != maximum)
            binWidth = (maximum - minimum) / (Math.Floor(25 * (maximum - minimum) / minimum) + 1);

        foreach (var (months, tolerance) in new[] { (1, 0.5), (3, 1), (6, 1.5) })
        {
            var period = new CalendarPeriod(months);
            if (period.IsNear(step.Length, binWidth, tolerance))
                return period.HasUsualLengths(step.Length, minimum, binWidth, intervals) ? period : null;
        }

        return null;
    }

    /// <summary>
    /// Get the same day and time after a number of periods. If the month is too short, the day is in the next month. Excel has
    /// no dates before the first date of the workbook, so such a date is 0.
    /// </summary>
    internal double Add(CalcContext ctx, double time, int count)
    {
        var day = Math.Floor(time);
        var seconds = Math.Round((time - day) * SecondsPerDay, MidpointRounding.AwayFromZero);
        if (seconds == SecondsPerDay)
            (day, seconds) = (day + 1, 0);

        var date = DateParts.From((int)day + ctx.DateSystemOffset);
        var month = date.Year * 12 + date.Month - 1 + count * Months;
        if (month / 12 < (ctx.Use1904DateSystem ? 1904 : 1900))
            return 0;

        var serialDate = new DateParts(month / 12, month % 12 + 1, date.Day).SerialDate - ctx.DateSystemOffset;
        return serialDate + seconds / SecondsPerDay;
    }

    /// <summary>
    /// Get the number of periods between two times. The part of a period is the part of its days.
    /// </summary>
    internal double GetCount(CalcContext ctx, double from, double to)
    {
        var count = (int)Math.Floor((to - from) / UsualDays);
        while (Add(ctx, from, count) > to)
            count--;

        if (to == 0 && Add(ctx, from, count) == 0)
            return count;

        while (Add(ctx, from, count + 1) <= to)
            count++;

        var start = Add(ctx, from, count);
        return count + (to - start) / (Add(ctx, from, count + 1) - start);
    }

    private bool IsNear(double length, double binWidth, double tolerance)
    {
        return length <= UsualDays + tolerance && length + binWidth >= UsualDays - tolerance;
    }

    /// <summary>
    /// Can the intervals be months or quarters? For example, 30 days three times without 31 days is not a sequence of months.
    /// </summary>
    private bool HasUsualLengths(double length, double minimum, double binWidth, double[] intervals)
    {
        if (intervals.Length < 3)
            return true;

        // Three equal quarters of 90 days do not exist.
        if (binWidth == 0)
            return intervals.Length == 3 && (Months == 1 || (Months == 3 && length > 90.5));

        if (Months == 6)
            return true;

        if (Months == 3)
        {
            var (shorter, middle, longer) = (CountDays(90), CountDays(91), CountDays(92));
            return !(shorter >= 3 && (middle == 0 || longer == 0)) && !(middle >= 4 && longer == 0) && !(longer >= 4 && middle == 0);
        }

        var (days30, days31) = (CountDays(30), CountDays(31));
        if ((days30 >= 3 && days31 == 0) || (days31 >= 5 && days30 == 0))
            return false;

        // February is a part of two intervals in a year of 12 intervals.
        return Count(27.5, 29.5, false) <= 2 || Count(29.5, 31.5, true) >= 10;

        int CountDays(int days) => Count(days - 0.5, days + 0.5, true);

        // Excel compares the bins of the intervals and not the intervals.
        int Count(double from, double to, bool includesEnd)
        {
            var (first, last) = (GetBin(from), GetBin(to));
            return intervals.Count(interval => GetBin(interval) >= first && (includesEnd ? GetBin(interval) <= last : GetBin(interval) < last));
        }

        double GetBin(double days) => Math.Floor((days - minimum) / binWidth);
    }
}
