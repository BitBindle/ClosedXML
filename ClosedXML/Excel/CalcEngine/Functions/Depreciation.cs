using System;
using static ClosedXML.Excel.CalcEngine.Functions.DateAndTime;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// The depreciation functions that need the depreciation of all periods before the requested one. They calculate it
    /// without a loop, because an asset can have a very large number of periods.
    /// </summary>
    internal static class Depreciation
    {
        internal static ScalarValue AmorDegrc(CalcContext ctx, double cost, double purchased, double firstPeriodEnd, double salvage, double period, double rate, double basis)
        {
            if (!FirstPeriod.Create(ctx, cost, purchased, firstPeriodEnd, salvage, period, rate, basis).TryPickT0(out var firstPeriod, out var error))
                return error;

            // Excel calculates an asset life between 2 and 3 years and between 4 and 5 years. Its documentation has the
            // error #NUM! for them.
            var life = Math.Ceiling(1 / rate);
            if (life < 3)
                return XLError.NumberInvalid;

            if (cost == salvage || period > life)
                return 0;

            var coefficient = life switch
            {
                <= 4 => 1.5,
                <= 6 => 2,
                _ => 2.5,
            };
            var degressiveRate = rate * coefficient;
            var firstDepreciation = Math.Min(cost * degressiveRate * firstPeriod.Fraction, cost - salvage);
            if (period == 0)
                return RoundDepreciation(firstDepreciation);

            var fullPeriods = Math.Floor(period);
            if (fullPeriods == 0)
                return 0;

            // An incomplete first period moves the rest of its depreciation to one extra period.
            var lastPeriod = firstPeriod.IsFull ? life - 2 : life - 1;

            // The rate can't grow to 50% before the last period if this period is the first one. Then all periods keep the
            // degressive rate.
            if (lastPeriod < 2)
                lastPeriod = double.PositiveInfinity;

            var periodsBefore = Math.Min(fullPeriods, lastPeriod - 1) - 1;
            var value = (cost - RoundDepreciation(firstDepreciation)) * GetRemainingPart(degressiveRate, periodsBefore);
            if (fullPeriods < lastPeriod - 1)
                return value < salvage ? 0 : RoundDepreciation(value * degressiveRate);

            // The period before the last one has 50% of the value, and the last period has the rest.
            value /= 2;
            if (fullPeriods == lastPeriod - 1)
                return value * 2 < salvage ? 0 : RoundDepreciation(value);

            return fullPeriods > lastPeriod || value < salvage ? 0 : RoundDepreciation(value);
        }

        internal static ScalarValue AmorLinc(CalcContext ctx, double cost, double purchased, double firstPeriodEnd, double salvage, double period, double rate, double basis)
        {
            if (!FirstPeriod.Create(ctx, cost, purchased, firstPeriodEnd, salvage, period, rate, basis).TryPickT0(out var firstPeriod, out var error))
                return error;

            if (cost == salvage || period > Math.Ceiling(1 / rate))
                return 0;

            var depreciation = cost * rate;
            var available = cost - salvage;
            var firstDepreciation = Math.Min(depreciation * firstPeriod.Fraction, available);
            if (period == 0)
                return firstDepreciation;

            // Excel does not look at the salvage value for a period between 0 and 1.
            var fullPeriods = Math.Floor(period);
            if (fullPeriods == 0)
                return depreciation;

            var remaining = available - firstDepreciation - (fullPeriods - 1) * depreciation;
            return Math.Min(depreciation, Math.Max(remaining, 0));
        }

        internal static ScalarValue Vdb(CalcContext ctx, double cost, double salvage, double life, double startPeriod, double endPeriod, double factor, bool noSwitch)
        {
            if (cost < 0 || salvage < 0 || life <= 0 || startPeriod < 0 || endPeriod < startPeriod || endPeriod > life || factor < 0)
                return XLError.NumberInvalid;

            // The rate can't take more than the full value in one period.
            var rate = Math.Min(factor / life, 1);
            var startValue = GetValue(cost, startPeriod, life);
            if (noSwitch)
                return startValue - GetValue(cost, endPeriod, life);

            // Excel starts a new sequence of periods at the start period. There is a difference only if the start period
            // is not a whole number.
            return startValue - GetValue(startValue, endPeriod - startPeriod, life - startPeriod);

            // Get the value of the asset after a number of periods.
            double GetValue(double value, double periods, double remainingLife)
            {
                if (value == salvage || periods == 0)
                    return value;

                // The depreciation of an asset with a salvage value above its cost is negative. The first period has all of it.
                if (value < salvage)
                    return value + (salvage - value) * Math.Min(periods, 1);

                var switchPeriod = noSwitch ? double.PositiveInfinity : FindSwitchPeriod(value, remainingLife);
                if (periods <= switchPeriod)
                    return GetDecliningValue(value, periods);

                var switchValue = GetDecliningValue(value, switchPeriod);
                return switchValue - (switchValue - salvage) * ((periods - switchPeriod) / (remainingLife - switchPeriod));
            }

            // An incomplete period has a part of the depreciation of the full period.
            double GetDecliningValue(double value, double periods)
            {
                var fullPeriods = Math.Floor(periods);
                var start = Math.Max(value * GetRemainingPart(rate, fullPeriods), salvage);
                var end = Math.Max(start * (1 - rate), salvage);
                return start - (start - end) * (periods - fullPeriods);
            }

            // Get the first period with a straight-line depreciation that is greater than the declining balance one. All
            // periods after it also have a greater one.
            double FindSwitchPeriod(double value, double remainingLife)
            {
                // The straight-line depreciation of the last period takes the full rest of the value.
                var low = -1.0;
                var high = Math.Ceiling(remainingLife) - 1;
                while (true)
                {
                    ctx.ThrowIfCancelled();
                    var middle = Math.Floor(low + (high - low) / 2);
                    if (middle <= low || middle >= high)
                        return high;

                    var middleValue = value * GetRemainingPart(rate, middle);
                    if (middleValue - salvage > middleValue * rate * (remainingLife - middle))
                        high = middle;
                    else
                        low = middle;
                }
            }
        }

        /// <summary>
        /// Get the part of the value that remains after a number of periods of a declining balance.
        /// </summary>
        private static double GetRemainingPart(double rate, double periods)
        {
            return periods == 0 ? 1 : Math.Exp(periods * XLMath.LogOnePlus(-rate));
        }

        private static double RoundDepreciation(double depreciation) => XLMath.Round(depreciation, 0);

        /// <summary>
        /// The first period of <c>AMORDEGRC</c> and <c>AMORLINC</c>. It starts at the purchase of the asset.
        /// </summary>
        /// <param name="Fraction">The part of the depreciation of a full year.</param>
        /// <param name="IsFull">Does the period have the depreciation of a full year?</param>
        private readonly record struct FirstPeriod(double Fraction, bool IsFull)
        {
            internal static OneOf<FirstPeriod, XLError> Create(CalcContext ctx, double cost, double purchased, double firstPeriodEnd, double salvage, double period, double rate, double basis)
            {
                if (!TryGetDate(ctx, purchased, out int startDate) || !TryGetDate(ctx, firstPeriodEnd, out int endDate))
                    return XLError.IncompatibleValue;

                if (startDate > endDate || cost < 0 || salvage < 0 || salvage > cost || period < 0 || rate <= 0)
                    return XLError.NumberInvalid;

                if (!DayCount.TryCreate(basis, out var dayCount) || dayCount.IsActualPer360)
                    return XLError.NumberInvalid;

                var start = DateParts.From(ctx, startDate);
                var days = dayCount.GetDays(GetDepreciationDate(start), GetDepreciationDate(DateParts.From(ctx, endDate)));
                var fraction = days / dayCount.GetYearLength(ctx, start, start);
                return fraction > 0
                    ? new FirstPeriod(fraction, false)
                    : new FirstPeriod(1, true);

                // The actual days of Excel don't have February 29.
                DateParts GetDepreciationDate(DateParts date)
                {
                    return dayCount.IsActual && date is { Month: 2, Day: 29 } ? date with { Day = 28 } : date;
                }
            }
        }
    }
}
