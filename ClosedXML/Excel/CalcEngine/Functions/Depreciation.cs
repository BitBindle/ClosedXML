using System;
using static ClosedXML.Excel.CalcEngine.Functions.DateAndTime;

namespace ClosedXML.Excel.CalcEngine.Functions
{
    /// <summary>
    /// The functions of the depreciation.
    /// </summary>
    /// <remarks>
    /// The functions have the steps of Excel, so also their rounding errors. The steps of <c>DB</c>, <c>DDB</c>, <c>SYD</c>,
    /// <c>VDB</c>, <c>AMORLINC</c> and <c>AMORDEGRC</c> are from the project DnaCalc. See also <see cref="RegisterMath"/>.
    /// </remarks>
    internal static class Depreciation
    {
        /// <summary>
        /// The maximum number of periods that <c>VDB</c>, <c>AMORLINC</c> and <c>AMORDEGRC</c> calculate one by one. The other
        /// periods have a formula without a loop. Its last digits can be different from Excel.
        /// </summary>
        private const int MaxPeriods = 100_000;

        /// <summary>
        /// Check an argument of <c>AMORLINC</c> and <c>AMORDEGRC</c>. Excel checks a date before it reads the next argument, and
        /// the other arguments before it reads the basis.
        /// </summary>
        internal static bool CheckArgument(CalcContext ctx, int index, ReadOnlySpan<double> args)
        {
            const int rateIndex = 5;
            if (index is 1 or 2)
                return TryGetDate(ctx, args[index], out int _);

            if (index != rateIndex)
                return true;

            var (cost, purchased, firstPeriodEnd) = (args[0], args[1], args[2]);
            var (salvage, period, rate) = (args[3], args[4], args[5]);
            return cost > 0 && salvage >= 0 && salvage <= cost && period >= 0 && rate > 0 && Math.Truncate(purchased) <= Math.Truncate(firstPeriodEnd);
        }

        internal static AnyValue Db(double cost, double salvage, double life, double period, double month)
        {
            month = XLMath.ToLowerWholeNumber(month);
            if (cost < 0 || salvage < 0 || !IsPositive(life) || !IsPositive(period) || month is < 1 or > 12)
                return XLError.NumberInvalid;

            // Only the rate uses the fraction of the life. The error of a binary fraction is not a fraction, e.g. in 0.7/0.1.
            var fullPeriods = ToCount(XLMath.SnapToInteger(life));
            var lastPeriod = ToCount(XLMath.SnapToInteger(period));

            // An incomplete first year moves the rest of its depreciation to one extra year.
            var isExtraPeriod = lastPeriod == fullPeriods + 1L;
            if (lastPeriod > fullPeriods && !(isExtraPeriod && month < 12))
                return XLError.NumberInvalid;

            if (double.IsSubnormal(life))
                return XLError.DivisionByZero;

            if (cost == 0)
                return 0;

            var rate = GetFixedRate(cost, salvage, life);
            if (!double.IsFinite(rate))
                return XLError.NumberInvalid;

            if (rate == 0)
                return 0;

            var depreciation = Multiply(Multiply(cost, rate), month / 12);
            var value = RegisterMath.Subtract(cost, depreciation);
            for (var i = 2; i <= Math.Min(lastPeriod, fullPeriods) && double.IsFinite(value); i++)
            {
                depreciation = Multiply(value, rate);
                if (depreciation == 0)
                    break;

                value = RegisterMath.Subtract(value, depreciation);
            }

            if (!double.IsFinite(value))
                return XLError.NumberInvalid;

            return isExtraPeriod
                ? Multiply(Multiply(Divide(value, 12), rate), 12 - month)
                : depreciation;

            // Excel reads the number as an integer without a sign, and then uses it as an integer with a sign.
            static int ToCount(double number) => unchecked((int)(number >= uint.MaxValue ? uint.MaxValue : (uint)number));
        }

        /// <summary>
        /// Get the rate of <c>DB</c>. It has 3 decimal places.
        /// </summary>
        /// <returns>The rate, or a number that is not finite if Excel has an error.</returns>
        private static double GetFixedRate(double cost, double salvage, double life)
        {
            // Excel uses 0 for a ratio that is too large. It has an error only if the power has no steps.
            var ratio = Divide(salvage, cost);
            var exponent = Divide(1, life);
            if (exponent == 0 && double.IsInfinity(ratio))
                return double.NaN;

            var remainingPart = GetPower(ToZeroIfInfinite(ratio), exponent);
            return double.IsInfinity(remainingPart)
                ? double.NaN
                : XLMath.Round(RegisterMath.Subtract(1, XLMath.ToZeroIfSubnormal(remainingPart)), 3);
        }

        internal static AnyValue Ddb(double cost, double salvage, double life, double period, double factor)
        {
            if (cost < 0 || salvage < 0 || !IsPositive(life) || !IsPositive(period) || factor <= 0 || period > life)
                return XLError.NumberInvalid;

            if (double.IsSubnormal(life))
                return XLError.DivisionByZero;

            return GetDecliningDepreciation(cost, salvage, life, period, factor);
        }

        /// <summary>
        /// Get the depreciation of one period of a declining balance.
        /// </summary>
        /// <returns>The depreciation. If it is not finite, Excel has an error.</returns>
        private static double GetDecliningDepreciation(double cost, double salvage, double life, double period, double factor)
        {
            var rate = Divide(factor, life);
            var remainingPart = period <= 1 ? 1 : GetPower(Math.Max(RegisterMath.Subtract(1, rate), 0), period - 1);
            var value = RegisterMath.Multiply(cost, XLMath.ToZeroIfSubnormal(remainingPart));
            var depreciation = Multiply(value, rate);
            var available = RegisterMath.Subtract(value, salvage);
            return XLMath.IsZeroAsLogical(available) && double.IsFinite(depreciation)
                ? available
                : Math.Max(Math.Min(depreciation, double.IsFinite(depreciation) ? available : depreciation), 0);
        }

        /// <summary>
        /// Get a power as <c>POWER</c>, but without its errors.
        /// </summary>
        /// <param name="value">The base. It is not negative.</param>
        /// <param name="exponent">The exponent. It is not negative.</param>
        private static double GetPower(double value, double exponent)
        {
            if (exponent == 0)
                return 1;

            if (value == 0)
                return 0;

            if (exponent == 0.5)
                return RegisterMath.Sqrt(value);

            // Excel uses 0 for a product that is too large.
            return exponent == Math.Truncate(exponent) && exponent < uint.MaxValue
                ? XLMath.Pow(value, exponent).TryPickT0(out var power, out _) ? power : 0
                : Math.Exp(ToZeroIfInfinite(Multiply(exponent, ElementaryMath.Log(value))));
        }

        internal static ScalarValue Syd(CalcContext ctx, double cost, double salvage, double life, double period)
        {
            if (salvage < 0 || !IsPositive(life) || !IsPositive(period) || IsPositive(period - life))
                return XLError.NumberInvalid;

            // The calculation of the remaining life loses the same digits as Excel for a very long life.
            var firstPart = RegisterMath.Add(life, 1);
            var sumOfYears = XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(life, firstPart) / 2);
            if (sumOfYears == 0 || !double.IsFinite(sumOfYears))
                return XLError.DivisionByZero;

            var available = XLMath.ToZeroIfSubnormal(RegisterMath.Subtract(cost, salvage));
            return Divide(RegisterMath.Multiply(available, RegisterMath.Subtract(firstPart, period)), sumOfYears);
        }

        internal static ScalarValue AmorDegrc(CalcContext ctx, double cost, double purchased, double firstPeriodEnd, double salvage, double period, double rate, double basis)
        {
            if (!GetFirstYearFraction(ctx, purchased, firstPeriodEnd, basis).TryPickT0(out var yearFraction, out var error))
                return error;

            // Excel calculates an asset life between 2 and 3 years and between 4 and 5 years. Its documentation has the
            // error #NUM! for them.
            var life = Math.Ceiling(Divide(1, rate));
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
            var degressiveRate = Multiply(rate, coefficient);
            var firstDepreciation = Multiply(cost, Multiply(degressiveRate, yearFraction));

            // A first period without a depreciation has the length of a full year.
            var isFirstPeriodFull = !double.IsNormal(firstDepreciation);
            if (isFirstPeriodFull)
                firstDepreciation = Multiply(cost, degressiveRate);

            firstDepreciation = RoundDepreciation(Math.Min(firstDepreciation, RegisterMath.Subtract(cost, salvage)));
            if (period == 0)
                return firstDepreciation;

            var value = RegisterMath.Subtract(cost, firstDepreciation);
            var fullPeriods = Math.Floor(period);
            if (fullPeriods == 0 || !double.IsFinite(value))
                return 0;

            // An incomplete first period moves the rest of its depreciation to one extra period.
            var lastPeriod = isFirstPeriodFull ? life - 2 : life - 1;

            // The rate can't grow to 50% before the last period if this period is the first one. Then all periods keep the
            // degressive rate.
            if (lastPeriod < 2)
                lastPeriod = double.PositiveInfinity;

            if (fullPeriods > lastPeriod)
                return 0;

            // Excel subtracts each depreciation from the value. A long life needs too many steps, so it starts with a power.
            // The number of steps comes first, because the subtraction of 1 does not change a very large number.
            var steps = (int)Math.Min(fullPeriods - 1, MaxPeriods);
            value *= GetRemainingPart(degressiveRate, fullPeriods - 1 - steps);
            for (var periodsLeft = steps; value >= salvage && value > 0; periodsLeft--)
            {
                ctx.ThrowIfCancelled();

                // The period before the last one has 50% of the value, and the last period has the rest.
                var periodsToEnd = lastPeriod - fullPeriods + periodsLeft;
                var depreciation = periodsToEnd switch
                {
                    0 => value,
                    1 => Multiply(value, 0.5),
                    _ => Multiply(value, degressiveRate),
                };
                if (periodsLeft == 0)
                    return RoundDepreciation(depreciation);

                value = Math.Max(RegisterMath.Subtract(value, depreciation), 0);
            }

            return 0;
        }

        internal static ScalarValue AmorLinc(CalcContext ctx, double cost, double purchased, double firstPeriodEnd, double salvage, double period, double rate, double basis)
        {
            if (!GetFirstYearFraction(ctx, purchased, firstPeriodEnd, basis).TryPickT0(out var yearFraction, out var error))
                return error;

            var available = RegisterMath.Subtract(cost, salvage);
            if (available == 0)
                return 0;

            var yearDepreciation = ToZeroIfNotNormal(RegisterMath.Multiply(cost, rate));
            var firstDepreciation = Multiply(cost, Multiply(rate, yearFraction));

            // A first period without a depreciation has the length of a full year.
            if (!double.IsNormal(firstDepreciation))
                firstDepreciation = yearDepreciation;

            if (period == 0)
                return Math.Min(firstDepreciation, available);

            var life = Math.Ceiling(Divide(1, rate));
            if (life == 0 || (period >= 1 && period > life))
                return 0;

            // Excel does not look at the salvage value for a period between 0 and 1.
            if (period < 1)
                return yearDepreciation;

            var remaining = RegisterMath.Subtract(available, firstDepreciation);
            if (!double.IsFinite(remaining))
                return 0;

            // Excel subtracts each depreciation from the value. A long life needs too many steps, so it starts with a product.
            var periodsBefore = Math.Floor(period) - 1;
            var steps = Math.Min(periodsBefore, MaxPeriods);
            remaining -= (periodsBefore - steps) * yearDepreciation;
            for (var i = 0; i < steps && remaining > 0; i++)
            {
                ctx.ThrowIfCancelled();
                remaining = RegisterMath.Subtract(remaining, yearDepreciation);
            }

            return Math.Min(yearDepreciation, Math.Max(remaining, 0));
        }

        internal static ScalarValue Vdb(CalcContext ctx, double cost, double salvage, double life, double startPeriod, double endPeriod, double factor, bool noSwitch)
        {
            if (cost < 0 || salvage < 0 || life < 0 || startPeriod < 0 || endPeriod < startPeriod || endPeriod > life || factor < 0)
                return XLError.NumberInvalid;

            if (life == 0)
                return XLError.DivisionByZero;

            var depreciation = noSwitch
                ? GetDecliningSum(ctx, cost, salvage, life, startPeriod, endPeriod, factor)
                : VariableDepreciation.GetSum(ctx, cost, salvage, life, startPeriod, endPeriod, factor);
            return depreciation ?? GetSumOfManyPeriods(ctx, cost, salvage, life, startPeriod, endPeriod, factor, noSwitch);
        }

        /// <summary>
        /// Get the depreciation of an interval without a change to the straight-line depreciation.
        /// </summary>
        /// <returns>The depreciation, or <c>null</c> if there are too many periods.</returns>
        private static ScalarValue? GetDecliningSum(CalcContext ctx, double cost, double salvage, double life, double startPeriod, double endPeriod, double factor)
        {
            var sum = 0.0;
            var year = Math.Floor(startPeriod);
            for (var i = 0; i < MaxPeriods; i++)
            {
                ctx.ThrowIfCancelled();
                var depreciation = GetDecliningDepreciation(cost, salvage, life, year + 1, factor);
                if (!double.IsFinite(depreciation))
                    return XLError.NumberInvalid;

                if (year == endPeriod)
                    return sum;

                // Excel subtracts the part of the period before the interval from the part before its end.
                var endPart = 1 - Math.Max(RegisterMath.Subtract(year + 1, endPeriod), 0);
                var startPart = Math.Max(startPeriod - year, 0);
                sum = RegisterMath.Add(sum, RegisterMath.Subtract(Multiply(depreciation, endPart), Multiply(depreciation, startPart)));
                year++;
                if (depreciation == 0 || year >= endPeriod)
                    return sum;
            }

            return null;
        }

        /// <summary>
        /// Get the depreciation of an interval without a loop, because an asset can have a very large number of periods.
        /// </summary>
        private static ScalarValue GetSumOfManyPeriods(CalcContext ctx, double cost, double salvage, double life, double startPeriod, double endPeriod, double factor, bool noSwitch)
        {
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

        /// <summary>
        /// Is a number positive for Excel? A very small number is zero.
        /// </summary>
        private static bool IsPositive(double number) => number > 0 && !XLMath.IsZeroAsLogical(number);

        private static double ToZeroIfNotNormal(double number) => double.IsNormal(number) ? number : 0;

        private static double ToZeroIfInfinite(double number) => double.IsFinite(number) ? number : 0;

        /// <summary>
        /// A product or a quotient that is too small for a double is zero in Excel.
        /// </summary>
        private static double Multiply(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

        /// <inheritdoc cref="Multiply"/>
        private static double Divide(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));

        private static double RoundDepreciation(double depreciation) => XLMath.Round(depreciation, 0);

        /// <summary>
        /// The periods of <c>VDB</c>. The depreciation changes to the straight-line depreciation if this one is greater.
        /// </summary>
        private struct VariableDepreciation
        {
            private readonly double _salvage;
            private readonly double _rate;
            private double _value;
            private double _remainingLife;
            private double? _straightLine;
            private int _periods;

            private VariableDepreciation(double salvage, double rate, double value, double remainingLife)
            {
                _salvage = salvage;
                _rate = rate;
                _value = value;
                _remainingLife = remainingLife;
            }

            /// <summary>
            /// Get the depreciation of an interval.
            /// </summary>
            /// <returns>The depreciation, or <c>null</c> if there are too many periods.</returns>
            internal static ScalarValue? GetSum(CalcContext ctx, double cost, double salvage, double life, double startPeriod, double endPeriod, double factor)
            {
                var rate = Divide(factor, life);
                var declining = Multiply(cost, rate);
                var available = RegisterMath.Subtract(cost, salvage);
                var straightLine = Divide(available, life);
                if (!double.IsFinite(rate) || !double.IsFinite(declining) || !double.IsFinite(straightLine))
                    return XLError.NumberInvalid;

                if (cost >= salvage && IsGreater(straightLine, Math.Min(declining, available)))
                    return Multiply(straightLine, RegisterMath.Subtract(endPeriod, startPeriod));

                // Excel moves the fraction of the start period to the first period.
                var fraction = startPeriod - Math.Floor(startPeriod);
                var firstPart = Multiply(Math.Max(Math.Min(declining, available), 0), fraction);
                var periods = new VariableDepreciation(salvage, rate, RegisterMath.Subtract(cost, firstPart), RegisterMath.Subtract(life, fraction));
                var before = periods.Move(ctx, 0, Math.Floor(startPeriod), isInterval: false);
                if (before is null || before.Value.IsError)
                    return before;

                return startPeriod == endPeriod
                    ? periods.GetEmptyInterval()
                    : periods.Move(ctx, startPeriod, endPeriod, isInterval: true);
            }

            /// <summary>
            /// Get the depreciation from one position to another one and change the value of the asset.
            /// </summary>
            private ScalarValue? Move(CalcContext ctx, double position, double end, bool isInterval)
            {
                var sum = 0.0;
                while (position < end)
                {
                    ctx.ThrowIfCancelled();
                    if (++_periods > MaxPeriods)
                        return null;

                    var declining = Multiply(_value, _rate);
                    var available = RegisterMath.Subtract(_value, _salvage);
                    var straightLine = Divide(available, _remainingLife);

                    // Excel does this division also if it does not use the result.
                    if (!double.IsFinite(declining) || !double.IsFinite(straightLine))
                        return XLError.NumberInvalid;

                    var depreciation = GetDepreciation(declining, available, straightLine);
                    var rest = RegisterMath.Subtract(end, position);
                    var part = _straightLine is null ? Math.Min(rest, 1) : rest;
                    if (part != 1)
                        depreciation = Multiply(depreciation, part);

                    sum = RegisterMath.Add(sum, depreciation);
                    _value = RegisterMath.Subtract(_value, depreciation);
                    _remainingLife -= part;

                    // The sum of the position and 1 can be less than the end because of its rounding.
                    if (_straightLine is not null || (isInterval && rest <= 1))
                        break;

                    position = RegisterMath.Add(position, 1);
                }

                return double.IsFinite(sum) ? sum : XLError.NumberInvalid;
            }

            private double GetDepreciation(double declining, double available, double straightLine)
            {
                if (_straightLine is null && declining > available)
                    return available;

                if (!IsGreater(_straightLine ?? straightLine, Math.Min(declining, available)))
                    return Math.Min(declining, available);

                _straightLine ??= straightLine;
                return _straightLine.Value;
            }

            /// <summary>
            /// An interval without a length has no depreciation, but Excel looks at the depreciation of its period.
            /// </summary>
            private readonly ScalarValue GetEmptyInterval()
            {
                var declining = Multiply(_value, _rate);
                var takesRest = double.IsFinite(declining) && declining > RegisterMath.Subtract(_value, _salvage);
                if (_straightLine is null && !takesRest && _remainingLife == 0)
                    return XLError.DivisionByZero;

                if (!double.IsFinite(declining))
                    return XLError.NumberInvalid;

                return 0;
            }

            private static bool IsGreater(double straightLine, double declining) => IsPositive(straightLine - declining);
        }

        /// <summary>
        /// Get the part of a year from the purchase to the end of the first period. It is negative for the days from 1900-02-28
        /// to 1900-02-29, because the 30/360 day count moves the first one to the end of the month.
        /// </summary>
        private static OneOf<double, XLError> GetFirstYearFraction(CalcContext ctx, double purchased, double firstPeriodEnd, double basis)
        {
            if (!TryGetDate(ctx, purchased, out int startDate) || !TryGetDate(ctx, firstPeriodEnd, out int endDate))
                return XLError.NumberInvalid;

            if (!DayCount.TryCreate(basis, out var dayCount) || dayCount.IsActualPer360)
                return XLError.NumberInvalid;

            var start = DateParts.From(startDate + ctx.DayCountOffset);
            var end = DateParts.From(endDate + ctx.DayCountOffset);
            var days = dayCount.GetDays(GetDepreciationDate(start), GetDepreciationDate(end));
            return RegisterMath.Divide(days, dayCount.GetYearLength(ctx, start, start));

            // The actual days of Excel don't have February 29, but they have the day 60, 1900-02-29.
            DateParts GetDepreciationDate(DateParts date)
            {
                return dayCount.IsActual && date is { Year: not 1900, Month: 2, Day: 29 } ? date with { Day = 28 } : date;
            }
        }
    }
}
