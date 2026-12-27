using System;
using ClosedXML.Excel.CalcEngine.Functions;

namespace ClosedXML.Excel.CalcEngine
{
    /// <summary>
    /// The payments of a security after the settlement: the coupons and the redemption at the last coupon.
    /// </summary>
    /// <remarks>
    /// The price and the yield have the steps of Excel, so also their rounding errors. The steps are from the project
    /// DnaCalc. See also <see cref="RegisterMath"/>. A security can have 32,000 coupons.
    /// </remarks>
    internal readonly record struct SecurityPayments
    {
        /// <summary>
        /// The number of coupons per year.
        /// </summary>
        internal required int Frequency { get; init; }

        /// <summary>
        /// The interest of one full period.
        /// </summary>
        internal required double Coupon { get; init; }

        /// <summary>
        /// The amount of the first coupon.
        /// </summary>
        internal required double FirstCoupon { get; init; }

        /// <summary>
        /// The number of coupons after the first one.
        /// </summary>
        internal required int RegularCoupons { get; init; }

        /// <summary>
        /// The interest that the buyer pays to the seller.
        /// </summary>
        internal required double AccruedInterest { get; init; }

        internal required double Redemption { get; init; }

        /// <summary>
        /// The time from the settlement to the next coupon date. The length of a period is 1.
        /// </summary>
        internal required double TimeToPeriodEnd { get; init; }

        /// <summary>
        /// The number of full periods between the next coupon date and the first coupon. Only a long first period has them.
        /// </summary>
        internal int FullPeriods { get; init; }

        /// <summary>
        /// Is the first period short or long? Excel then adds the present values in a different order.
        /// </summary>
        internal bool HasOddFirstPeriod { get; init; }

        /// <summary>
        /// The number of regular coupons for the slope of the price. Excel does not use the length of the first period here.
        /// </summary>
        internal required int SlopeCoupons { get; init; }

        /// <summary>
        /// The time to the first coupon for the slope of the price.
        /// </summary>
        internal required double SlopeTime { get; init; }

        /// <summary>
        /// Get the present value of the payments without the accrued interest.
        /// </summary>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="yield">The annual yield.</param>
        /// <param name="price">The price for a redemption value of 100.</param>
        internal bool TryGetPrice(CalcContext ctx, double yield, out double price)
        {
            price = double.NaN;
            var growth = RegisterMath.Add(1, yield / Frequency);
            var timeToFirstCoupon = RegisterMath.Add(TimeToPeriodEnd, FullPeriods);
            if (!TryGetDiscount(growth, timeToFirstCoupon, out var discount) ||
                !TryGetDiscount(growth, RegisterMath.Add(timeToFirstCoupon, RegularCoupons), out var lastDiscount))
                return false;

            var first = Divide(FirstCoupon, discount);
            var redemption = Divide(Redemption, lastDiscount);
            var coupons = HasOddFirstPeriod ? 0 : first;
            for (var i = 1; i <= RegularCoupons; i++)
            {
                ctx.ThrowIfCancelled();
                if (!TryGetDiscount(growth, RegisterMath.Add(TimeToPeriodEnd, FullPeriods + i), out discount))
                    return false;

                coupons = RegisterMath.Add(coupons, Divide(Coupon, discount));
            }

            var sum = HasOddFirstPeriod
                ? RegisterMath.Add(RegisterMath.Add(redemption, first), coupons)
                : RegisterMath.Add(coupons, redemption);
            price = RegisterMath.Subtract(sum, AccruedInterest);
            return double.IsFinite(price);
        }

        /// <summary>
        /// Find the annual yield for a price by Newton's method.
        /// </summary>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="price">The price.</param>
        /// <param name="rate">The annual interest rate.</param>
        /// <param name="years">The time to the maturity in years.</param>
        internal ScalarValue FindYield(CalcContext ctx, double price, double rate, double years)
        {
            const int maxIterations = 100;
            const double accuracy = 1e-10;
            var yield = GetFirstYield(price, rate, years);
            for (var iteration = 1; iteration <= maxIterations; iteration++)
            {
                // A yield below -100% has a price only on a coupon date.
                var growth = RegisterMath.Add(1, RegisterMath.Divide(yield, Frequency));
                var isInRange = growth > 0 || (growth < 0 && !HasOddFirstPeriod);
                if (!isInRange || !TryGetPrice(ctx, yield, out var value) || !TryGetSlope(ctx, growth, out var slope, out var isComplete))
                    return XLError.NumberInvalid;

                // A slope of zero ends the search.
                var change = Divide(RegisterMath.Subtract(value, price), slope);
                if (double.IsInfinity(change))
                    return yield;

                // Excel has an error if only the last iteration is exact enough.
                if (Math.Abs(change) <= accuracy)
                    return iteration < maxIterations ? yield : XLError.NumberInvalid;

                if (!isComplete || double.IsNaN(change))
                    return XLError.NumberInvalid;

                yield = RegisterMath.Subtract(yield, change);
            }

            return double.IsFinite(yield) ? yield : XLError.NumberInvalid;
        }

        /// <summary>
        /// Get the first estimate of the yield. It uses a redemption value of 100 for each security.
        /// </summary>
        private static double GetFirstYield(double price, double rate, double years)
        {
            var premium = RegisterMath.Subtract(price, 100);
            var interest = Multiply(Multiply(years, rate), 100);
            var capital = RegisterMath.Add(Multiply(years, 100), Divide(Multiply(premium, years), 2));
            capital = RegisterMath.Add(capital, Divide(premium, 4));
            return double.IsFinite(capital) ? Divide(RegisterMath.Subtract(interest, premium), capital) : double.NaN;
        }

        /// <summary>
        /// Get the derivative of the price for the yield.
        /// </summary>
        /// <param name="ctx">Calculation context.</param>
        /// <param name="growth">The growth of one period.</param>
        /// <param name="slope">The derivative.</param>
        /// <param name="isComplete">Does the slope have the part of the redemption? Excel ignores this part if it is too large.</param>
        private bool TryGetSlope(CalcContext ctx, double growth, out double slope, out bool isComplete)
        {
            slope = 0;
            isComplete = false;
            var coupons = 0d;
            var divisor = double.NaN;
            for (var i = 0; i < SlopeCoupons; i++)
            {
                ctx.ThrowIfCancelled();
                if (!TryGetDiscount(growth, RegisterMath.Add(SlopeTime, i + 1), out var discount))
                    return false;

                divisor = Multiply(Frequency, discount);
                if (!double.IsFinite(divisor))
                    return false;

                coupons = RegisterMath.Add(coupons, Divide(Multiply(RegisterMath.Add(SlopeTime, i), Coupon), divisor));
            }

            // The redemption is at the time of the last coupon.
            var redemption = Divide(Multiply(RegisterMath.Add(SlopeTime, SlopeCoupons - 1), Redemption), divisor);
            isComplete = double.IsFinite(redemption);
            slope = -(isComplete ? RegisterMath.Add(coupons, redemption) : coupons);
            return double.IsFinite(coupons);
        }

        private static bool TryGetDiscount(double growth, double time, out double discount)
        {
            return XLMath.Pow(growth, time, usesRegister: true).TryPickT0(out discount, out _);
        }

        /// <summary>
        /// A product or a quotient that is too small for a double is zero in Excel.
        /// </summary>
        private static double Multiply(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Multiply(x, y));

        /// <inheritdoc cref="Multiply"/>
        private static double Divide(double x, double y) => XLMath.ToZeroIfSubnormal(RegisterMath.Divide(x, y));
    }
}
