using System;
using static ClosedXML.Excel.CalcEngine.Functions.DateAndTime;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// The coupon dates of a security. The dates before and after the anchor have the same distance in months.
    /// </summary>
    /// <remarks>
    /// Each date has the day of the anchor, or the last day of a shorter month. If the anchor is the last day of its month,
    /// each date is the last day of its month.
    /// </remarks>
    /// <param name="Anchor">The coupon date with the index 0, e.g. the maturity date.</param>
    /// <param name="Frequency">The number of coupons per year: 1, 2 or 4.</param>
    internal readonly record struct CouponSchedule(DateParts Anchor, int Frequency)
    {
        private int MonthsPerPeriod => 12 / Frequency;

        /// <summary>
        /// Get a coupon date. A negative index is a date before the anchor.
        /// </summary>
        internal DateParts GetDate(int index)
        {
            // The anchor can be 1900-02-29. The other dates use the calendar without this day.
            if (index == 0)
                return Anchor;

            var date = Anchor.AddMonths(index * MonthsPerPeriod);
            return Anchor.IsLastDayOfMonth() ? date.EndOfMonth() : date;
        }

        /// <summary>
        /// Get the index of the last coupon date that is not after a date.
        /// </summary>
        internal int GetIndex(DateParts date)
        {
            var months = (date.Year - Anchor.Year) * 12 + date.Month - Anchor.Month;
            var index = (int)Math.Floor(months / (double)MonthsPerPeriod);
            return GetDate(index) > date ? index - 1 : index;
        }
    }
}
