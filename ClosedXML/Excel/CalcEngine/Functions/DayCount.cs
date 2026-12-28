using System;
using static ClosedXML.Excel.CalcEngine.Functions.DateAndTime;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// The day count convention of the <c>basis</c> argument. It gives the number of days between two dates and the length
    /// of a year or of a coupon period.
    /// </summary>
    internal readonly record struct DayCount
    {
        private const int Nasd30Per360 = 0;
        private const int ActualPerActual = 1;
        private const int ActualPer360 = 2;
        private const int ActualPer365 = 3;
        private const int European30Per360 = 4;

        private readonly int _basis;

        private DayCount(int basis)
        {
            _basis = basis;
        }

        /// <summary>
        /// Is the day count <c>Actual/Actual</c>?
        /// </summary>
        internal bool IsActualPerActual => _basis == ActualPerActual;

        /// <summary>
        /// Is the day count <c>Actual/360</c>? The functions for the French accounting system don't accept it.
        /// </summary>
        internal bool IsActualPer360 => _basis == ActualPer360;

        /// <summary>
        /// Does the day count use the days of the calendar? The other day counts have 30 days in each month.
        /// </summary>
        internal bool IsActual => _basis is ActualPerActual or ActualPer360 or ActualPer365;

        internal static bool TryCreate(double basis, out DayCount dayCount)
        {
            if (basis is not (>= 0 and < 5))
            {
                dayCount = default;
                return false;
            }

            dayCount = new DayCount((int)basis);
            return true;
        }

        /// <summary>
        /// The number of days from the start date to the end date. It is negative if the end date is the first one.
        /// </summary>
        internal int GetDays(DateParts start, DateParts end)
        {
            if (IsActual)
                return end.SerialDate - start.SerialDate;

            if (_basis == European30Per360)
                return Get360Days(start, Math.Min(start.Day, 30), end, Math.Min(end.Day, 30));

            var endDay = end.Day;
            if (endDay == 31 && start.Day >= 30)
                endDay = 30;

            // DAYS360 does not have this rule.
            var startsAtEndOfFebruary = IsEndOfFebruary(start);
            if (startsAtEndOfFebruary && IsEndOfFebruary(end))
                endDay = 30;

            return Get360Days(start, startsAtEndOfFebruary ? 30 : Math.Min(start.Day, 30), end, endDay);
        }

        /// <summary>
        /// The number of days between two dates of a coupon schedule. <c>US 30/360</c> uses the day 30 for the end of a
        /// month, so a full period has the same number of days in each month.
        /// </summary>
        internal int GetScheduleDays(DateParts start, DateParts end)
        {
            if (_basis != Nasd30Per360)
                return GetDays(start, end);

            return Get360Days(start, GetScheduleDay(start), end, GetScheduleDay(end));
        }

        /// <summary>
        /// The number of days of a year for a period between two dates. The first date is not after the second date.
        /// </summary>
        internal double GetYearLength(CalcContext ctx, DateParts start, DateParts end)
        {
            return _basis switch
            {
                ActualPerActual => GetActualYearLength(ctx, start, end),
                ActualPer365 => 365,
                _ => 360,
            };
        }

        /// <summary>
        /// The number of days of the year with a date.
        /// </summary>
        internal double GetLastYearLength(DateParts date)
        {
            return _basis switch
            {
                ActualPerActual => DateParts.IsLeapYear(date.Year) ? 366 : 365,
                ActualPer365 => 365,
                _ => 360,
            };
        }

        /// <summary>
        /// The number of days of a coupon period between two dates of a schedule.
        /// </summary>
        internal double GetPeriodLength(DateParts start, DateParts end, int frequency)
        {
            return _basis switch
            {
                ActualPerActual => GetDays(start, end),
                ActualPer365 => 365.0 / frequency,
                _ => 360.0 / frequency,
            };
        }

        /// <summary>
        /// The number of days of the coupon period with the issue date. <c>ACCRINT</c> divides the days from the issue date by it.
        /// </summary>
        internal double GetIssuePeriodLength(DateParts start, DateParts end, int frequency)
        {
            return _basis switch
            {
                ActualPer365 => 365.0 / frequency,
                ActualPer360 or Nasd30Per360 => Get360Days(start, GetDay(start), end, GetDay(end)),
                _ => GetDays(start, end),
            };

            // Only this length has 1900-02-29 as the end of a month.
            static int GetDay(DateParts date) => date.Month == 2 && date.Day == 29 ? 30 : GetScheduleDay(date);
        }

        /// <summary>
        /// The number of days from a date to the end of its coupon period.
        /// </summary>
        internal double GetDaysToPeriodEnd(DateParts start, DateParts date, DateParts end, double periodLength)
        {
            // The length is the same for each period, so the actual days of the two parts can have a different sum.
            return _basis is ActualPer360 or ActualPer365
                ? GetDays(date, end)
                : periodLength - GetDays(start, date);
        }

        private static int GetScheduleDay(DateParts date) => IsEndOfFebruary(date) ? 30 : Math.Min(date.Day, 30);

        private static int Get360Days(DateParts start, int startDay, DateParts end, int endDay)
        {
            return 360 * (end.Year - start.Year) + 30 * (end.Month - start.Month) + endDay - startDay;
        }

        /// <summary>
        /// Is the date the last day of February? The day counts use the calendar without 1900-02-29.
        /// </summary>
        private static bool IsEndOfFebruary(DateParts date) => date.Month == 2 && date.Day == (DateParts.IsLeapYear(date.Year) ? 29 : 28);

        private static double GetActualYearLength(CalcContext ctx, DateParts start, DateParts end)
        {
            var startYear = start.Year;
            var endYear = end.Year;

            // A period of one year or less uses the length of one year. It is a leap year only if the period has
            // February 29 or if the period is in one leap year.
            if (startYear == endYear)
                return DateParts.IsLeapYear(startYear) ? 366 : 365;

            var startsBeforeMarch = start.Month < 3;
            var endsAfterFebruary28 = end.Month > 2 || end is { Month: 2, Day: 29 };
            var isYearOrLess = startYear + 1 == endYear && (start.Month > end.Month || (start.Month == end.Month && start.Day >= end.Day));
            if (isYearOrLess)
            {
                var hasLeapDay = (DateParts.IsLeapYear(startYear) && startsBeforeMarch) ||
                                 (DateParts.IsLeapYear(endYear) && endsAfterFebruary28);
                return hasLeapDay ? 366 : 365;
            }

            var totalDays = 0;
            for (var year = startYear; year <= endYear; year++)
            {
                ctx.ThrowIfCancelled();

                // For purposes of average year, 1900 is not counted as a leap year
                totalDays += DateParts.IsLeapYear(year) ? 366 : 365;
            }

            return RegisterMath.Divide(totalDays, endYear - startYear + 1);
        }
    }
}
